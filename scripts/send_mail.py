"""승인된 메일 파일만 Gmail SMTP로 발송한다.

사용법:
    python scripts/send_mail.py work/mail/<이름>.md --dry-run   # 미리보기 (초안도 가능)
    python scripts/send_mail.py work/mail/<이름>.md             # status가 "승인"일 때만 발송

메일 파일 형식 (첨부는 쉼표로 구분, work/ 안의 파일만 가능, 없으면 비워 둠):
    ---
    to: sales@gpt-mro.example.com
    subject: 발주서 송부
    attachments: work/orders/PO-20261209-S01.xlsx
    status: 초안
    ---
    본문

설정 읽기, TEST_MODE, 오류 표시는 mail_test.py와 같은 함수를 쓴다.
"""

import argparse
import csv
import mimetypes
import re
import sys
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

from common import ROOT, ToolError, add_common_args, run, show
from mail_test import ConfigError, describe_error, load_config, send

STATUSES = ("초안", "승인", "발송")
KEYS = ("to", "subject", "attachments", "status")
LOG_COLUMNS = ["발송 시각", "메일 파일", "원래 수신처", "실제 수신처", "결과"]
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def read_mail(path):
    """(머리말 dict, 본문)"""
    try:
        text = path.read_text(encoding="utf-8-sig")
    except FileNotFoundError:
        raise ToolError(f"메일 파일이 없습니다: {show(path)}") from None
    except UnicodeDecodeError:
        raise ToolError(f"UTF-8로 저장해 주세요: {show(path)}") from None
    parts = re.fullmatch(r"---[ \t]*\n(.*?\n)---[ \t]*(?:\n(.*))?", text, re.DOTALL)
    if not parts:
        raise ToolError("메일 파일은 ---로 감싼 머리말로 시작해야 합니다.")

    head = {}
    for line in parts[1].splitlines():
        if not line.strip():
            continue
        key, colon, value = line.partition(":")
        key = key.strip()
        if not colon or key not in KEYS or key in head:
            raise ToolError(f"머리말을 읽을 수 없습니다: {line}")
        head[key] = value.strip()
    missing = [key for key in ("to", "subject", "status") if not head.get(key)]
    if missing:
        raise ToolError(f"머리말에 값이 없습니다: {', '.join(missing)}")
    if head["status"] not in STATUSES:
        raise ToolError(f"status는 {'/'.join(STATUSES)} 중 하나여야 합니다: {head['status']}")
    body = (parts[2] or "").strip()
    if not body:
        raise ToolError("메일 본문이 비어 있습니다.")
    return head, body + "\n"


def find_attachments(text, work):
    """work 폴더 안의 파일만 허용한다 (.env 같은 파일이 첨부되는 것을 막음)."""
    work = work.resolve()
    paths = []
    for name in filter(None, (part.strip() for part in (text or "").split(","))):
        path = (work.parent / name).resolve()
        if not path.is_relative_to(work):
            raise ToolError(f"work 폴더 밖의 파일은 첨부할 수 없습니다: {name}")
        if not path.is_file():
            raise ToolError(f"첨부 파일이 없습니다: {name}")
        paths.append(path)
    return paths


def build_message(config, head, body, attachments):
    recipient, subject = head["to"], head["subject"]
    if config["test_mode"]:
        recipient = config["test_recipient"]
        subject = f"[TEST → {head['to']}] {subject}"
    msg = EmailMessage()
    msg["From"] = config["address"]
    msg["To"] = recipient
    msg["Subject"] = subject
    msg.set_content(body)
    for path in attachments:
        # Windows 레지스트리 설정에 따라 달라지지 않게 xlsx는 직접 지정
        mime = XLSX if path.suffix.lower() == ".xlsx" else mimetypes.guess_type(path.name)[0]
        maintype, subtype = (mime or "application/octet-stream").split("/", 1)
        msg.add_attachment(
            path.read_bytes(), maintype=maintype, subtype=subtype, filename=path.name
        )
    return msg


def mark_sent(path):
    with path.open(encoding="utf-8", newline="") as f:
        text = f.read()
    # 본문에 status로 시작하는 줄이 있어도 머리말의 첫 줄만 바꾼다
    text = re.sub(r"(?m)^([ \t]*status[ \t]*:)[^\r\n]*", r"\1 발송", text, count=1)
    with path.open("w", encoding="utf-8", newline="") as f:
        f.write(text)


def check_writable(mail_path, log_path):
    """발송한 뒤에 기록하지 못하는 일을 줄이려고 미리 확인한다."""
    with mail_path.open("a", encoding="utf-8"):
        pass
    if log_path.exists():
        with log_path.open(encoding="utf-8-sig", newline="") as f:
            header = next(csv.reader(f), None)
        if header != LOG_COLUMNS:
            raise ToolError(
                f"{show(log_path)}의 열이 다릅니다 (3-1단계 발송 기록). "
                "reset.py로 초기화하거나 파일을 옮긴 뒤 다시 실행하세요. 발송하지 않았습니다."
            )
        with log_path.open("a", encoding="utf-8"):
            pass


def append_log(path, values):
    path.parent.mkdir(parents=True, exist_ok=True)
    is_new = not path.exists()
    with path.open("a", newline="", encoding="utf-8-sig" if is_new else "utf-8") as f:
        writer = csv.writer(f)
        if is_new:
            writer.writerow(LOG_COLUMNS)
        writer.writerow(values)


def send_mail(args):
    head, body = read_mail(args.mail)
    if not args.dry_run and head["status"] != "승인":
        raise ToolError(f"승인된 메일만 발송합니다. 현재 status: {head['status']}")
    attachments = find_attachments(head.get("attachments"), args.work)
    try:
        config = load_config(args.env)
    except ConfigError as exc:
        raise ToolError(str(exc)) from None
    try:
        msg = build_message(config, head, body, attachments)
    except ValueError as exc:
        raise ToolError(f"메일을 만들 수 없습니다: {describe_error(exc)}") from None
    recipient = str(msg["To"])

    print(f"테스트 모드: {'켜짐' if config['test_mode'] else '꺼짐'}")
    print(f"수신자: {recipient} (원래 수신처: {head['to']})")
    print(f"제목: {msg['Subject']}")
    print(f"첨부: {', '.join(path.name for path in attachments) or '없음'}")
    if args.dry_run:
        print(f"본문:\n{body}")
        print(f"[DRY-RUN] 발송하지 않았습니다. 현재 status: {head['status']}")
        return 0

    log_path = args.work / "mail" / "sent_log.csv"
    check_writable(args.mail, log_path)
    try:
        send(config, msg)
        result = "성공"
    except Exception as exc:  # 예외 원문에 인증 정보가 섞일 수 있어 종류만 출력
        result = f"실패: {describe_error(exc)}"
    print(f"발송 결과: {result}")

    failed = result != "성공"
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    record = [now, args.mail.name, head["to"], recipient, result]
    steps = [("발송 기록을 남기지", lambda: append_log(log_path, record))]
    if not failed:  # 중복 발송을 막는 상태 변경을 먼저 한다
        steps.insert(0, ("메일 파일의 status를 '발송'으로 바꾸지", lambda: mark_sent(args.mail)))
    for text, step in steps:
        try:
            step()
        except OSError as exc:
            failed = True
            print(
                f"[주의] 발송 결과는 위와 같지만 {text} 못했습니다 ({type(exc).__name__}). "
                "다시 발송하지 말고 파일을 확인하세요.",
                file=sys.stderr,
            )
    return int(failed)


def main(argv=None):
    parser = argparse.ArgumentParser(description="승인된 메일 발송")
    add_common_args(parser)
    parser.add_argument("mail", type=Path, help="메일 파일 (.md)")
    parser.add_argument("--env", type=Path, default=ROOT / ".env", help="메일 설정 파일")
    return run(send_mail, parser, argv)


if __name__ == "__main__":
    sys.exit(main())
