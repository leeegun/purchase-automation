"""시연을 처음 상태로 되돌린다: BOM·공급사 목록·프로젝트 정보 복원, inbox와 work 비우기.

사용법:
    python scripts/reset.py

주의: work/의 메일 발송 기록(sent_log.csv)과 발주서도 지워진다.
"""

import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SOURCES = [ROOT / "samples" / name for name in ("BOM.xlsx", "suppliers.csv", "project.json")]
DATA = ROOT / "data"
CLEAR_DIRS = [DATA / "inbox" / "quotes", DATA / "inbox" / "invoices", ROOT / "work"]


def show(path):
    return path.relative_to(ROOT).as_posix()


def main():
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")

    # 원본이 없으면 아무것도 지우기 전에 멈춘다
    missing = [show(path) for path in SOURCES if not path.exists()]
    if missing:
        print(f"[오류] 원본이 없습니다: {', '.join(missing)}", file=sys.stderr)
        print("먼저 python scripts/make_samples.py를 실행하세요.", file=sys.stderr)
        return 1

    targets = [p for d in CLEAR_DIRS if d.exists() for p in sorted(d.iterdir())]
    print("지우는 항목:")
    for target in targets:
        files = [p for p in target.rglob("*") if p.is_file()] if target.is_dir() else [target]
        for path in files or [target]:
            print(f"  - {show(path)}")
    if not targets:
        print("  (없음)")
    print("samples 원본으로 덮어쓰는 항목:")
    for source in SOURCES:
        print(f"  - {show(DATA / source.name)}")
    sys.stdout.flush()

    try:
        for directory in CLEAR_DIRS:
            directory.mkdir(parents=True, exist_ok=True)
        for source in SOURCES:
            shutil.copyfile(source, DATA / source.name)
        for target in targets:
            if target.is_dir():
                shutil.rmtree(target)
            else:
                target.unlink()
    except PermissionError as exc:
        print(f"[오류] 파일이 열려 있으면 닫고 다시 실행하세요: {exc.filename}", file=sys.stderr)
        return 1
    print("초기화 완료")
    return 0


if __name__ == "__main__":
    sys.exit(main())
