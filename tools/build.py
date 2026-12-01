"""一键打包：python tools/build.py

按 vision_backfill.spec 生成单文件 exe 到 dist/，构建中间文件放在 build/。
"""

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def main():
    cmd = [
        sys.executable, "-m", "PyInstaller", "vision_backfill.spec",
        "--noconfirm",
        "--distpath", str(ROOT / "dist"),
        "--workpath", str(ROOT / "build"),
    ]
    print("执行：", " ".join(cmd))
    code = subprocess.call(cmd, cwd=str(ROOT))
    if code == 0:
        exe = ROOT / "dist" / "视力数据回填工具.exe"
        size = exe.stat().st_size / 1024 / 1024 if exe.is_file() else 0
        print("\n构建完成：%s（%.1f MB）" % (exe, size))
    return code


if __name__ == "__main__":
    sys.exit(main())
