"""回归自检入口：python tests/test_selftest.py

等价于 `python src/vision_backfill.py --selftest`，只是把入口固定在 tests/ 下，
方便 CI 或其他接手者直接找到测试命令。
"""

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "src" / "vision_backfill.py"


def main():
    if not SRC.is_file():
        print("找不到源码：%s" % SRC)
        return 2
    result = subprocess.run([sys.executable, str(SRC), "--selftest"], cwd=str(ROOT))
    print("\nSELFTEST %s" % ("OK" if result.returncode == 0 else "FAILED"))
    return result.returncode


if __name__ == "__main__":
    sys.exit(main())
