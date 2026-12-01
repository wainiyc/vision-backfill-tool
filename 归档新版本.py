#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""视力数据回填工具 · 版本归档脚本

每次修改代码并重新打包后运行本脚本，自动把根目录的当前版本归档到
versions\\vX.Y.Z\\，生成版本说明并更新《版本总览.md》。历史版本不会被覆盖。

用法：
    python 归档新版本.py                        # 交互式
    python 归档新版本.py v1.1.0 "新增功能A；修复问题B"
"""

import hashlib
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent
VERSIONS_DIR = BASE / "versions"
OVERVIEW = BASE / "版本总览.md"
FILES = ["视力数据回填工具.exe", "vision_backfill.py", "使用说明.md"]
# 可选资源：图标与各版本 PDF 使用说明，存在则一并归档
OPTIONAL_FILES = ["app.ico", "开发文档.md"]
OPTIONAL_PATTERNS = ["视力数据回填工具_使用说明_v*.pdf",
                     "视力数据回填工具_开发文档_v*.pdf"]
VERSION_PATTERN = re.compile(r"^v(\d+)\.(\d+)\.(\d+)$")


def sha256(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def latest_version():
    latest = (0, 0, 0)
    if VERSIONS_DIR.is_dir():
        for entry in VERSIONS_DIR.iterdir():
            match = VERSION_PATTERN.match(entry.name)
            if entry.is_dir() and match:
                latest = max(latest, tuple(int(n) for n in match.groups()))
    return latest


def next_version():
    major, minor, patch = latest_version()
    return "v%d.%d.%d" % (major, minor, patch + 1)


def split_notes(text):
    parts = re.split(r"[\n；;]", text.strip())
    return [part.strip() for part in parts if part.strip()]


def update_overview(version, summary, date_text):
    lines = OVERVIEW.read_text(encoding="utf-8").splitlines()
    start = next(i for i, line in enumerate(lines) if line.strip() == "## 版本索引")
    separator = next(
        i for i in range(start, len(lines))
        if set(lines[i].strip().replace("|", "").replace(" ", "")) == {"-"}
    )
    last_row = separator
    for i in range(separator + 1, len(lines)):
        if lines[i].startswith("|"):
            last_row = i
        elif lines[i].strip() == "":
            break
    for i in range(separator + 1, last_row + 1):
        if "| 当前 |" in lines[i]:
            lines[i] = lines[i].replace("| 当前 |", "| 历史 |")
    short = summary.replace("\n", "；")
    if len(short) > 90:
        short = short[:90] + "…"
    lines.insert(
        last_row + 1,
        "| [%s](versions/%s/版本说明.md) | %s | %s | 当前 |"
        % (version, version, date_text, short),
    )
    OVERVIEW.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main():
    missing = [name for name in FILES if not (BASE / name).is_file()]
    if missing:
        print("错误：根目录缺少文件：" + "、".join(missing))
        return 1

    if len(sys.argv) >= 2:
        version = sys.argv[1].strip()
        summary = " ".join(sys.argv[2:]).strip()
    else:
        version = input("版本号（回车使用 %s）：" % next_version()).strip() or next_version()
        print("功能说明（可多行，空行结束）：")
        collected = []
        while True:
            line = input()
            if not line.strip():
                break
            collected.append(line)
        summary = "\n".join(collected)

    if not VERSION_PATTERN.match(version):
        print("错误：版本号格式应为 v数字.数字.数字，例如 v1.1.0")
        return 1
    if not summary:
        print("错误：功能说明不能为空")
        return 1

    target = VERSIONS_DIR / version
    if target.exists():
        print("错误：版本 %s 已存在，未覆盖。请换一个版本号。" % version)
        return 1

    target.mkdir(parents=True, exist_ok=False)
    archived = list(FILES)
    for name in FILES:
        shutil.copy2(BASE / name, target / name)
    for name in OPTIONAL_FILES:
        if (BASE / name).is_file():
            shutil.copy2(BASE / name, target / name)
            archived.append(name)
    for pattern in OPTIONAL_PATTERNS:
        for path in sorted(BASE.glob(pattern)):
            if path.is_file():
                shutil.copy2(path, target / path.name)
                archived.append(path.name)

    date_text = datetime.now().strftime("%Y-%m-%d")
    notes = split_notes(summary)
    note_lines = "\n".join("- " + item for item in notes) or "- （无）"
    hashes = "\n".join(
        "| %s | `%s` |" % (name, sha256(target / name)) for name in archived
    )
    description = (
        "# {version} 版本说明\n\n"
        "- **版本**：{version}\n"
        "- **归档日期**：{date}\n"
        "- **作者**：郗旺\n\n"
        "## 功能说明（相对上一版本）\n\n"
        "{notes}\n\n"
        "## 文件清单与校验值（SHA-256）\n\n"
        "| 文件 | SHA-256 |\n"
        "| --- | --- |\n"
        "{hashes}\n\n"
        "## 完整功能\n\n"
        "参见本目录《使用说明.md》；历史沿革参见根目录《版本总览.md》。\n"
    ).format(version=version, date=date_text, notes=note_lines, hashes=hashes)
    (target / "版本说明.md").write_text(description, encoding="utf-8")

    if OVERVIEW.is_file():
        update_overview(version, summary, date_text)

    print("归档完成：%s" % target)
    print("已生成：版本说明.md，并更新《版本总览.md》")
    return 0


if __name__ == "__main__":
    sys.exit(main())
