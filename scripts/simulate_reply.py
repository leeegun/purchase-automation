"""업체 회신 도착을 흉내 낸다: samples의 문서를 data/inbox로 복사한다.

사용법:
    python scripts/simulate_reply.py quotes     # 1차 견적서 Q1, Q2, Q3
    python scripts/simulate_reply.py requote    # 재견적서 Q2R
    python scripts/simulate_reply.py invoices   # 거래명세표 I1, I2, I3
"""

import argparse
import json
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
INBOX = ROOT / "data" / "inbox"

REPLIES = {
    "quotes": ("quotes", ["Q1", "Q2", "Q3"]),
    "requote": ("quotes", ["Q2R"]),
    "invoices": ("invoices", ["I1", "I2", "I3"]),
}


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="업체 회신 흉내")
    parser.add_argument("kind", choices=REPLIES, help="도착시킬 문서 종류")
    folder, ids = REPLIES[parser.parse_args(argv).kind]

    scenario = json.loads((SAMPLES / "scenario.json").read_text(encoding="utf-8"))
    names = {doc["ID"]: doc["파일명"] for doc in scenario["문서"]}
    sources = [SAMPLES / folder / names[doc_id] for doc_id in ids]
    missing = [path.name for path in sources if not path.exists()]
    if missing:
        print(f"[오류] 샘플 문서가 없습니다: {', '.join(missing)}", file=sys.stderr)
        print("먼저 python scripts/make_samples.py를 실행하세요.", file=sys.stderr)
        return 1

    target = INBOX / folder
    target.mkdir(parents=True, exist_ok=True)
    for source in sources:
        shutil.copyfile(source, target / source.name)
        print(f"도착: data/inbox/{folder}/{source.name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
