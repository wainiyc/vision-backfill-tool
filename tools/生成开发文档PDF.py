#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把《开发文档.md》转成 PDF：封面（手绘）+ 流式正文（Qt 富文本）+ 页脚。

用法：
    python 生成开发文档PDF.py
"""

import html
import os
import re
import sys

from PyQt6.QtCore import QMarginsF, QRectF, QSizeF, Qt
from PyQt6.QtGui import (QColor, QFont, QPageLayout, QPageSize, QPainter,
                         QPdfWriter, QPen, QPixmap, QTextDocument)
from PyQt6.QtWidgets import QApplication

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))   # 仓库根目录
MD_PATH = os.path.join(ROOT, "docs", "开发文档.md")
ICON_PATH = os.path.join(ROOT, "assets", "app_icon_256.png")

VERSION = "v5.0.2"
AUTHOR = "郗旺"
DOC_DATE = "2026-11-24"
CJK = "Microsoft YaHei"
OUT_DIR = os.path.join(ROOT, "docs", "pdf")
OUT_PDF = os.path.join(OUT_DIR, "视力数据回填工具_开发文档_%s.pdf" % VERSION)

CSS = """
body { font-family: '%(font)s'; font-size: 10pt; color: #24303f; }
h1 { font-size: 17pt; color: #16324f; font-weight: bold; }
h2 { font-size: 13pt; color: #1f4a73; font-weight: bold; }
h3 { font-size: 11pt; color: #24608f; font-weight: bold; }
p { font-size: 10pt; }
li { font-size: 10pt; }
.hint { color: #5b6d84; font-size: 9pt; }
.mono { font-family: 'Consolas'; font-size: 9pt; color: #1f4a73; }
.code { font-family: 'Consolas'; font-size: 8.5pt; color: #16324f;
        background-color: #f1f5fa; }
th { background-color: #e8f1fb; color: #16324f; font-size: 9pt; font-weight: bold; }
td { font-size: 9pt; }
.quote { color: #52627a; font-size: 9.5pt; }
""" % {"font": CJK}


def esc(text):
    return html.escape(text, quote=False)


def inline(text):
    """行内格式：`code` 与 **加粗**，其余转义。"""
    out = []
    for part in re.split(r"(`[^`]+`)", text):
        if len(part) > 2 and part.startswith("`") and part.endswith("`"):
            out.append('<span class="mono">%s</span>' % esc(part[1:-1]))
        else:
            s = esc(part)
            s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)
            out.append(s)
    return "".join(out)


def split_row(line):
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|"):
        line = line[:-1]
    return [cell.strip() for cell in line.split("|")]


def is_sep_row(cells):
    return all(re.fullmatch(r":?-{2,}:?", cell.replace(" ", "")) for cell in cells if cell)


def table_html(rows, page_w):
    """按各列内容长度分配列宽，限制在 10%~52% 之间，并整体缩放到页宽内。"""
    cols = max(len(r) for r in rows)
    weights = []
    for c in range(cols):
        longest = max((len(r[c]) if c < len(r) else 0) for r in rows)
        weights.append(max(6, min(longest, 60)))
    total = float(sum(weights))
    widths = [max(int(page_w * 0.10), int(page_w * (w / total) * 0.97)) for w in weights]

    # 各列的最小宽度叠加后可能超过页宽，按比例缩回，避免右侧被裁切
    limit = int(page_w * 0.98)
    if sum(widths) > limit:
        widths = [max(40, int(w * limit / float(sum(widths)))) for w in widths]

    out = ['<table width="%d" border="1" cellspacing="0" cellpadding="4">' % sum(widths)]
    for index, row in enumerate(rows):
        is_head = index == 0
        out.append('<tr bgcolor="#e8f1fb">' if is_head else "<tr>")
        for c, text in enumerate(row):
            tag = "th" if is_head else "td"
            out.append('<%s width="%d">%s</%s>' % (tag, widths[c], inline(text), tag))
        out.append("</tr>")
    out.append("</table>")
    return "".join(out)


def md_to_html(md_text, page_w):
    lines = md_text.replace("\r\n", "\n").split("\n")
    out = []
    i = 0
    n = len(lines)
    # 这些章节从新一页开始，避免大表格恰好落在页底被截断
    force_break = {"七、缺陷与踩坑记录", "附录 A：核心常量"}

    while i < n:
        line = lines[i]
        stripped = line.strip()

        # 代码块
        if stripped.startswith("```"):
            i += 1
            buf = []
            while i < n and not lines[i].strip().startswith("```"):
                buf.append(lines[i])
                i += 1
            i += 1
            out.append('<p class="code">%s</p>' % "<br>".join(esc(t) for t in buf))
            continue

        # 表格：连续的 | 开头行
        if stripped.startswith("|"):
            rows = []
            while i < n and lines[i].strip().startswith("|"):
                cells = split_row(lines[i])
                if not is_sep_row(cells):
                    rows.append(cells)
                i += 1
            if rows:
                out.append(table_html(rows, page_w))
            continue

        # 标题
        m = re.match(r"^(#{1,4})\s+(.*)$", stripped)
        if m:
            level = len(m.group(1))
            text = m.group(2).replace("**", "")
            style = ""
            if text.strip() in force_break:
                style = ' style="page-break-before:always"'
            out.append("<h%d%s>%s</h%d>" % (level, style, inline(text), level))
            i += 1
            continue

        # 引用
        if stripped.startswith(">"):
            buf = []
            while i < n and lines[i].strip().startswith(">"):
                buf.append(lines[i].strip().lstrip(">").strip())
                i += 1
            out.append('<p class="quote">%s</p>' % "<br>".join(inline(t) for t in buf))
            continue

        # 列表
        if re.match(r"^(\d+\.|[-*])\s+", stripped):
            ordered = bool(re.match(r"^\d+\.", stripped))
            items = []
            while i < n:
                cur = lines[i].strip()
                if not cur:
                    # 空行后若仍是列表项则继续（宽松处理）
                    if i + 1 < n and re.match(r"^(\d+\.|[-*])\s+", lines[i + 1].strip()):
                        i += 1
                        continue
                    break
                if re.match(r"^(\d+\.|[-*])\s+", cur):
                    text = re.sub(r"^(\d+\.|[-*])\s+", "", cur)
                    items.append(text)
                    i += 1
                elif items and cur.startswith("  "):
                    items[-1] += " " + cur.strip()
                    i += 1
                else:
                    break
            tag = "ol" if ordered else "ul"
            out.append("<%s>%s</%s>" % (tag, "".join("<li>%s</li>" % inline(t) for t in items), tag))
            continue

        # 水平线或空行
        if not stripped or re.fullmatch(r"-{3,}", stripped):
            i += 1
            continue

        # 普通段落（连续非空行合并）
        buf = [stripped]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if (not nxt or nxt.startswith(("#", "|", ">", "```"))
                    or re.match(r"^(\d+\.|[-*])\s+", nxt)):
                break
            buf.append(nxt)
            i += 1
        out.append("<p>%s</p>" % inline(" ".join(buf)))

    return "".join(out)


def draw_cover(painter, page_w, page_h, offset_x, offset_y):
    painter.save()
    painter.translate(-offset_x, -offset_y)
    painter.fillRect(QRectF(0, 0, page_w, page_h), QColor("#f2f5fa"))
    band_h = page_h * 0.42
    painter.fillRect(QRectF(0, 0, page_w, band_h), QColor("#16324f"))
    painter.fillRect(QRectF(0, band_h, page_w, page_h * 0.010), QColor("#2a6391"))

    if os.path.isfile(ICON_PATH):
        side = int(page_w * 0.15)
        pm = QPixmap(ICON_PATH).scaled(side, side, Qt.AspectRatioMode.KeepAspectRatio,
                                       Qt.TransformationMode.SmoothTransformation)
        cx = page_w / 2
        cy = band_h * 0.30
        painter.setBrush(QColor("#ffffff"))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawEllipse(QRectF(cx - side * 0.74, cy - side * 0.74,
                                   side * 1.48, side * 1.48))
        painter.drawPixmap(int(cx - pm.width() / 2), int(cy - pm.height() / 2), pm)

    title_font = QFont(CJK, 28)
    title_font.setBold(True)
    painter.setFont(title_font)
    painter.setPen(QColor("#ffffff"))
    ty = band_h * 0.56
    painter.drawText(QRectF(0, ty, page_w, page_h * 0.07),
                     Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop,
                     "视力数据回填工具")

    painter.setFont(QFont(CJK, 14))
    painter.setPen(QColor("#bcd4ea"))
    painter.drawText(QRectF(0, ty + page_h * 0.065, page_w, page_h * 0.04),
                     Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop,
                     "开发文档　%s" % VERSION)

    info = [("作者：%s" % AUTHOR, 13, True),
            ("文档日期：%s" % DOC_DATE, 12, False),
            ("适用版本：v1.0.0 ～ %s（当前 %s）" % (VERSION, VERSION), 12, False),
            ("技术栈：Python 3.13 + PyQt6 + openpyxl + PyInstaller", 12, False)]
    y = band_h + page_h * 0.085
    for text, size, bold in info:
        font = QFont(CJK, size)
        font.setBold(bold)
        painter.setFont(font)
        line_h = painter.fontMetrics().height()
        painter.setPen(QColor("#24303f"))
        painter.drawText(QRectF(0, y, page_w, line_h),
                         Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop, text)
        y += line_h + page_h * 0.020

    card_x = page_w * 0.12
    card_y = page_h * 0.755
    card_w = page_w * 0.76
    card_h = page_h * 0.145
    painter.setBrush(QColor("#e8f1fb"))
    painter.setPen(QPen(QColor("#c8d9ec"), 1))
    painter.drawRoundedRect(QRectF(card_x, card_y, card_w, card_h), 8, 8)
    painter.setPen(QColor("#1f4a73"))
    painter.setFont(QFont(CJK, 10))
    painter.drawText(QRectF(card_x, card_y + card_h * 0.18, card_w, card_h * 0.28),
                     Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter,
                     "面向维护者：业务规则 · 系统架构 · 版本演进 · 缺陷与踩坑")
    painter.setPen(QColor("#52627a"))
    painter.drawText(QRectF(card_x, card_y + card_h * 0.50, card_w, card_h * 0.28),
                     Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter,
                     "配套《使用说明》面向最终用户，本文档面向二次开发与交接")
    painter.restore()


def build_pdf(md_text):
    os.makedirs(OUT_DIR, exist_ok=True)
    writer = QPdfWriter(OUT_PDF)
    writer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
    writer.setPageMargins(QMarginsF(17, 15, 17, 13), QPageLayout.Unit.Millimeter)
    writer.setResolution(96)
    writer.setTitle("视力数据回填工具 开发文档 %s" % VERSION)
    writer.setCreator(AUTHOR)

    res = writer.resolution()
    content = writer.pageLayout().paintRectPixels(res)
    full = writer.pageLayout().fullRectPixels(res)
    page_w, page_h = content.width(), content.height()
    footer_h = int(res * 0.44)

    doc = QTextDocument()
    doc.setDefaultFont(QFont(CJK, 10))
    doc.setDocumentMargin(0)
    doc.setTextWidth(page_w)
    doc.setHtml("<html><head><style>%s</style></head><body>%s</body></html>"
                % (CSS, md_to_html(md_text, page_w)))
    doc.setPageSize(QSizeF(page_w, page_h - footer_h))

    flow_pages = max(1, doc.pageCount())
    total = flow_pages + 1

    painter = QPainter(writer)
    if not painter.isActive():
        raise RuntimeError("PDF 绘制初始化失败")

    draw_cover(painter, full.width(), full.height(), content.x(), content.y())

    body_h = page_h - footer_h
    for index in range(flow_pages):
        writer.newPage()
        painter.save()
        painter.translate(0, -index * body_h)
        doc.drawContents(painter, QRectF(0, index * body_h, page_w, body_h))
        painter.restore()

        fy = body_h + footer_h * 0.36
        painter.setPen(QPen(QColor("#dbe6f2"), 1))
        painter.drawLine(int(page_w * 0.02), int(fy - footer_h * 0.20),
                         int(page_w * 0.98), int(fy - footer_h * 0.20))
        painter.setPen(QColor("#6b7c93"))
        painter.setFont(QFont(CJK, 8))
        painter.drawText(QRectF(page_w * 0.02, fy, page_w * 0.55, footer_h * 0.5),
                         Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                         "视力数据回填工具　开发文档　%s" % VERSION)
        painter.drawText(QRectF(page_w * 0.60, fy, page_w * 0.38, footer_h * 0.5),
                         Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                         "第 %d 页 / 共 %d 页" % (index + 2, total))

    painter.end()
    return total


def main():
    if not os.path.isfile(MD_PATH):
        raise SystemExit("找不到源文件：%s" % MD_PATH)
    with open(MD_PATH, encoding="utf-8-sig") as handle:
        md_text = handle.read()
    app = QApplication.instance() or QApplication(sys.argv)
    total = build_pdf(md_text)
    print("已生成：%s（共 %d 页）" % (OUT_PDF, total))
    app.quit()


if __name__ == "__main__":
    main()
