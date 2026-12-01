#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成《视力数据回填工具》PDF 使用说明（含软件截图与注意事项）。

排版方式：封面用 QPainter 手绘（满版色块），正文用 QTextDocument 自动流式分页，
图片以居中块插入（避免文字被图片切开），最后由 QPainter 叠加页脚与页码。

依赖：PyQt6。截图位于 _pdf_assets 目录，封面图标使用 app_icon_256.png。
"""

import os
import sys

from PyQt6.QtCore import QMarginsF, QRectF, QSizeF, QUrl, Qt
from PyQt6.QtGui import (QColor, QFont, QPageLayout, QPageSize, QPainter,
                         QPdfWriter, QPen, QPixmap, QTextDocument)
from PyQt6.QtWidgets import QApplication

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))   # 仓库根目录
ASSETS = os.path.join(ROOT, "assets", "screenshots")
ICON_PATH = os.path.join(ROOT, "assets", "app_icon_256.png")

VERSION = "v5.0.2"
AUTHOR = "郗旺"
OUT_DIR = os.path.join(ROOT, "docs", "pdf")
OUT_PDF = os.path.join(OUT_DIR, "视力数据回填工具_使用说明_%s.pdf" % VERSION)
CJK = "Microsoft YaHei"

CSS = """
body { font-family: '%(font)s'; font-size: 10.5pt; color: #24303f; }
h1 { font-size: 18pt; color: #16324f; font-weight: bold; }
h2 { font-size: 13.5pt; color: #1f4a73; font-weight: bold; }
h3 { font-size: 11.5pt; color: #24608f; font-weight: bold; }
p { font-size: 10.5pt; }
.hint { color: #5b6d84; font-size: 9.5pt; }
.mono { font-family: 'Consolas'; font-size: 9.5pt; color: #1f4a73; }
th { background-color: #e8f1fb; color: #16324f; font-size: 9.5pt; font-weight: bold; }
td { font-size: 9.5pt; }
.danger { color: #9a3412; font-weight: bold; font-size: 10.5pt; }
""" % {"font": CJK}

CAP_STYLE = "color:#6b7c93;font-size:9pt"


def table(widths, rows, header=True):
    out = ['<table width="%d" border="1" cellspacing="0" cellpadding="5">' % sum(widths)]
    for index, row in enumerate(rows):
        is_head = header and index == 0
        out.append('<tr bgcolor="#e8f1fb">' if is_head else "<tr>")
        for col, text in enumerate(row):
            tag = "th" if is_head else "td"
            out.append('<%s width="%d">%s</%s>' % (tag, widths[col], text, tag))
        out.append("</tr>")
    out.append("</table>")
    return "".join(out)


def figure(name, caption, width):
    return ('<p align="center"><img src="%s" width="%d"></p>'
            '<p align="center" style="%s">%s</p>') % (name, width, CAP_STYLE, caption)


def build_html(page_w):
    w = int(page_w)
    t2 = (int(w * 0.24), int(w * 0.76))
    t3 = (int(w * 0.20), int(w * 0.52), int(w * 0.28))
    img_w = int(w * 0.92)

    parts = []
    parts.append("""
<h1>一、软件简介</h1>
<p>本工具把「视力检查数据表」中的视力数据，按学生身份自动回填到「信息表（台账）」中，
并输出一份异常信息记录便于人工核对。软件完全离线运行，数据不上传网络。</p>
<p>默认按学生的 <b>姓名拼音 + 性别 + 出生日期</b> 三项匹配；如需更严格的核对，可开启
<b>「按学籍号匹配」</b>：先按学籍号核对身份，校验不通过再退回三要素匹配。</p>

<h1>二、运行环境与启动</h1>
<p>支持 Windows 10 / 11，无需安装 Office 或 Python。双击
<span class="mono">视力数据回填工具.exe</span> 即可运行；启动后默认全屏，
按 <b>F11</b> 或点击右上角「退出全屏 (F11)」可在全屏与窗口间切换。</p>

<h1>三、使用前准备</h1>
<p>开始回填前建议先完成以下三步，可以避免大部分问题：</p>
<p><b>① 备份原信息表。</b>回填会覆盖视力列，请先复制一份原始台账留存。</p>
<p><b>② 确认两表的列名。</b>数据表至少包含姓名、出生日期、性别与 8 个视力字段；
信息表在此基础上还需要备注列（可选 OK 镜列、班级等）。开启学籍号匹配时，两表都要有学籍号列。</p>
<p><b>③ 准备输出位置。</b>两个输出文件不要与原始文件同名同路径，程序会拦截覆盖。</p>

<h1>四、界面说明</h1>
<p>界面自上而下分为四块：顶部标题栏、选项条（学籍号开关）、左右双栏映射区、底部导出区。每个面板除「文件」「工作表」外，还有一行「表头」——用于指定或自动识别列名所在行。</p>
""" + table(t2, [
        ("区域", "作用"),
        ("顶部标题栏", "显示软件名称、版本号、当前匹配方式、作者与全屏按钮。"),
        ("选项条", "「按学籍号匹配」开关。关闭时只按三要素匹配；开启后两侧出现学籍号映射项。"),
        ("① 数据表（来源）", "选择视力数据文件与工作表，配置各字段对应哪一列。"),
        ("② 信息表（回填目标）", "选择要回填的台账文件与工作表，配置字段映射。"),
        ("底部导出区", "选择导出格式与两个输出文件位置，以及「开始回填」按钮、进度条与状态提示。"),
    ]) + figure(
        "main.png",
        "图 1　主界面（默认不启用学籍号匹配，两侧均不显示学籍号映射项）", img_w
    ) + """
<p>开启「按学籍号匹配」后，两张表都会出现学籍号映射行（带蓝色标签），
且<b>必须分别配置</b>后才能开始回填。</p>
""" + figure(
        "sid_on.png",
        "图 2　开启学籍号匹配后，两侧出现学籍号映射行", img_w
    ) + """
<h1 style="page-break-before:always">五、操作流程</h1>
<h2>第 1 步　决定匹配方式</h2>
<p>多数情况保持「按学籍号匹配」关闭即可；若学籍号可能存在录入错误、需要按学籍号核对，再打开开关。
开启后<b>两张表都必须配置学籍号列</b>，缺任一张都无法开始回填。</p>

<h2>第 2 步　选择数据表</h2>
<p>在左侧「① 数据表（来源）」点击「浏览文件」，选择 <span class="mono">.xls</span> 或
<span class="mono">.xlsx</span> 文件，再选择存放数据的工作表。程序会按列名自动匹配字段，
例如「学生姓名」→姓名、「出生年月日」→出生日期、「左裸眼视力」→左眼裸眼视力。</p>

<h2>第 3 步　核对映射</h2>
<p>确认每个字段都指向正确的列。左右眼、球镜/柱镜/轴位不会互相错配，同一列也不会被两个字段同时占用。
姓名、出生日期、性别为<b>必填</b>；「是否为角膜塑形镜（OK镜）佩戴者」在信息表侧为<b>可选</b>。</p>

<h2>第 4 步　选择信息表</h2>
<p>在右侧「② 信息表（回填目标）」同样选择文件与工作表并核对映射。开启学籍号匹配时，
两侧的学籍号行都会出现，需分别确认。</p>

<h2>第 5 步　设置输出</h2>
<p>「导出格式」默认跟随信息表原格式，也可强制 <span class="mono">xls</span> 或
<span class="mono">xlsx</span>。点击「回填结果」右侧「选择...」指定保存位置；
「异常信息」会自动填为「主文件名_异常信息记录」，也可另行指定。</p>

<h2>第 6 步　开始回填</h2>
<p>点击「开始回填」，界面不会卡死，底部进度条显示进度。完成后弹窗显示：有效行数、
成功匹配数（含按学籍号匹配数）、未查询到数、冲突行数、三张异常表各自行数、
OK 镜默认填「否」行数，以及两个输出文件路径。</p>

<h1>六、匹配规则</h1>
<h2>1. 三要素匹配（开关关闭时唯一方式）</h2>
<p>姓名转为拼音（全拼、连写、无声调、小写）；出生日期统一为「年-月-日」；
性别归一化为男/女（男、男性、M、male、1 视为男；女、女性、F、female、2 视为女）。
三者全部一致才算匹配，比较时忽略大小写和空格。</p>

<h2>2. 开启学籍号匹配时</h2>
""" + table((int(w * 0.40), int(w * 0.60)), [
        ("情形", "处理方式"),
        ("学籍号为空，或信息表找不到该学籍号", "不记异常，直接按三要素匹配。"),
        ("学籍号一致，两侧三要素都只有一种并相符", "按学籍号匹配，回填视力数据。"),
        ("学籍号相同但三要素不一致", "记「学籍号与系统内不一致：具体哪一项」，再按三要素匹配。"),
        ("同一学籍号对应多个不同学生", "记「同学籍号对应多人」，再按三要素匹配。"),
        ("记了学籍号异常但三要素匹配成功",
         "照常回填数据，异常原因改写为「此条数据已匹配进，只是学籍号不一致」。"),
    ]) + """
<h2>3. 多条记录与冲突</h2>
<p>数据表中同名同生日同性别（或同学籍号）有多条时：<b>没有任何视力数据的行先被过滤</b>，
不参与冲突判断，但仍列入异常表；剩余有数据的行只有一条则正常回填；仍有多条则判为冲突，
信息表对应行的视力列留白并备注「同名同生日多条记录」，交由人工核对。</p>
<p>被过滤的行如果同组另一条有效数据已经成功写入信息表，异常原因后会标注
「有视力数据一条已记录」，表示该学生其实已经回填。</p>

<h2>4. 视力数据完整性（必须 8 项齐全）</h2>
<p>回填要求 8 个视力字段<b>全部有值</b>。数据表某条记录只要缺任意一项，就不写入信息表，
直接记入异常表，避免把不完整的数据填进台账。</p>
""" + table((int(w * 0.36), int(w * 0.64)), [
        ("情形", "处理方式"),
        ("8 项视力全部有值", "正常回填。"),
        ("缺 1～7 项", "不回填；异常原因「视力数据不完整：8 项视力中仅 N 项有值（缺 M 项），未导入」。"),
        ("8 项全部为空（且同组只有这一条）", "不回填；异常原因「视力数据不完整：8 项视力均无数据，未导入」。"),
        ("同名同生日下另有一条完整数据且已写入",
         "残缺行仍留在异常表，原因追加「；同名同生日另一条完整数据已写入」。"),
    ]) + """
<p>信息表对应行的<b>备注列会写「信息不完整」</b>，视力列保持原值不动，便于一眼看出该学生为什么没填上。
若姓名、出生日期或性别缺失，则优先判定为「无法匹配」，其次才判「信息不完整」。</p>

<h2>5. 表头识别（国家级模板可直接导入）</h2>
<p>常见筛查模板并不是「第 1 行就是列名」，本版本已能自动处理：</p>
""" + table((int(w * 0.34), int(w * 0.66)), [
        ("模板情况", "程序怎么处理"),
        ("第 1 行是合并的大标题，第 2 行才是列名", "自动识别，跳过标题行，无需手工删行。"),
        ("「裸眼视力」横跨「右眼 / 左眼」两级表头", "勾选「表头占两行」，自动拼成「右眼裸眼视力」。"),
        ("列名写成「右眼屈光球镜S / 柱镜C / 轴位A」", "自动对应到球镜、柱镜、轴位，无需改列名。"),
        ("第 1 行就是列名（普通表）", "保持默认「自动识别表头」即可。"),
        ("自动识别偏了一行", "在「表头」下拉里直接选「第 1～4 行」。"),
        ("信息表没有备注列", "备注列可不映射，异常原因仍完整记录在异常表中。"),
    ]) + """
<p>自动识别会扫描前 12 行，取能对上最多已知字段的那一行；识别到两级表头时会自动判断。</p>

<h2>6. 批量处理多个工作表</h2>
<p>数据表选中文件后<b>默认就是「全部工作表（批量）」</b>（文件含多个工作表时），并会弹出确认框：
确认「是否从全部 N 个工作表中提取」，选「No」则只处理第一个工作表。</p>
<p>「工作表」下拉最后一项是「<b>全部工作表（批量）</b>」，选中后会把该文件里所有 sheet
依次回填到同一张信息表，结果合并成一份输出，适合「按年级分 sheet」的筛查模板。</p>
<p>若数据表一行都没读到，程序会直接提示检查「表头」设置与工作表选择，不会悄悄跑出
「全部未查询到」的假结果。</p>
<p>批量时异常表会多一列「<b>来源工作表</b>」，标明每条异常来自哪个 sheet，便于回原表核对。</p>
<p class="hint">要求各 sheet 的表头完全一致；若某个 sheet 结构不同，程序会直接报错并指出是哪个 sheet，
避免列错位把数据写错。信息表每次只处理一个工作表。</p>

<h1>七、输出文件说明</h1>
<p>每次运行产生两个文件：</p>
""" + table(t2, [
        ("文件", "内容"),
        ("回填结果", "以原信息表为底稿，只写入视力列（异常时写备注），"
                    "保留原表名、列名、列顺序与常用格式。信息不完整的行备注写「信息不完整」。"),
        ("异常信息记录", "一个工作簿，内含三张表，列出未能正常写入或需人工核对的数据表行。"),
    ]) + """
<p>「异常信息记录」工作簿内的三张表：</p>
""" + table(t3, [
        ("工作表", "收录内容", "说明"),
        ("异常信息记录", "同名同生日多条未写入、无视力数据已过滤、视力数据不完整", "冲突/过滤/不完整"),
        ("信息表中未找到", "信息表里找不到该学生，或姓名/出生日期/性别缺失", "匹配不到"),
        ("学籍号问题", "学籍号不一致、同学籍号对应多人、已匹配进仅学籍号不一致",
         "关闭学籍号匹配时为空表"),
    ]) + """
<p>三张表列结构一致：前三列是「异常原因」「组号」「处理结果」，其后是数据表除视力列外的信息列
与 8 个视力列；若数据表含 OK 镜列，统一放在最后一列。</p>
<p><b>组号</b>：每张表内按三要素分组，同一学生的多条异常记录排在一起并标同一个组号
（G1、G2…），方便上下对比。</p>
<p><b>处理结果</b>：标明该行数据是「已写入」还是「未写入」信息表。学籍号不一致但数据已回填的行
会标「已写入」，便于区分。</p>

<h1>八、注意事项</h1>
<p class="hint">以下内容直接关系到数据准确性，请务必阅读。</p>

<p class="danger">1. 运行前请先备份原信息表。</p>
<p>回填会改写输出文件中的 8 个视力列：空白单元格会被填入，已有数值会被覆盖；异常时备注列也会被覆盖。
请保留一份原始台账，以便核对或回退。</p>

<p class="danger">2. 两个输出文件不能与输入文件同路径。</p>
<p>程序会拦截并提示，避免覆盖原始数据表或信息表。</p>

<p class="danger">3. 务必核对字段映射。</p>
<p>姓名、出生日期、性别为必填；开启学籍号匹配时学籍号也为必填。映射错误会导致结果全错。
映射配置不会保存，每次打开软件都建议重新确认一遍。</p>

<p class="danger">4. 出生日期必须是可识别的日期。</p>
<p>支持「1990/1/2」「1990-01-02」「1990年1月2日」以及 Excel 日期格式；
无法识别的写法会导致该行匹配不上。</p>

<p class="danger">5. 冲突行需要人工处理。</p>
<p>被判为冲突的信息表行，视力列留白、备注写「同名同生日多条记录」。程序不会猜测该写哪一条，
请对照异常表中的组号人工核对后填写。</p>

<p class="danger">6. 学籍号开关关闭时不做任何学籍号校验。</p>
<p>此时即使两表都填了学籍号也不会参与匹配，异常文件中的「学籍号问题」表为空。</p>

<p class="danger">7. 导出为 .xls 时样式可能有差异。</p>
<p>Excel 97-2003 格式能力有限，合并单元格、条件格式等复杂样式可能无法完全保留，建议优先使用 .xlsx。</p>

<p class="danger">8. 视力数据必须 8 项齐全才会回填。</p>
<p>数据表某条记录只要缺任意一项视力数据，就不会写入信息表，而是记入异常表并在信息表备注写
「信息不完整」。请把缺失的视力数据补齐后重新运行，不要手工拼凑。</p>

<p class="danger">9. 处理大文件需要时间。</p>
<p>上万行数据可能需要数十秒，请等待进度条走完、完成弹窗出现后再关闭程序。</p>

<h1 style="page-break-before:always">九、常见问题</h1>
""" + table((int(w * 0.42), int(w * 0.58)), [
        ("问题", "解决办法"),
        ("提示「请为【…】配置字段：学籍号」",
         "已开启学籍号匹配，但该表没选学籍号列。到对应面板的学籍号行选择正确列，或关闭开关。"),
        ("信息表很多行显示「未查询到」",
         "检查数据表是否缺该学生、姓名或日期写法能否识别、性别是否缺失。"),
        ("信息表备注显示「信息不完整」",
         "数据表里该学生有记录，但 8 项视力没有全部填写。补齐缺失项后重新运行即可。"),
        ("数据明明有，却没写进信息表",
         "多半是信息表里同名同生日同性别有多行，被判为冲突。查看异常文件对应组号后人工核对。"),
        ("提示「两个输出文件不能使用同一路径」",
         "把「回填结果」与「异常信息」指向不同文件名即可。"),
        ("窗口是全屏，想切换", "按 F11，或点击右上角「退出全屏 (F11)」。"),
        ("异常表里出现「已写入」的行",
         "说明该行只是学籍号与系统不一致，数据其实已回填成功，无需重复处理。"),
    ]) + """
<p class="hint">如需调整匹配口径或增加字段，请联系作者说明使用场景后再修改程序。</p>
<p class="hint">作者：%s　　版本：%s　　适用系统：Windows 10 / 11</p>
""" % (AUTHOR, VERSION))
    return "".join(parts)


def draw_cover(painter, page_w, page_h, offset_x, offset_y):
    painter.save()
    painter.translate(-offset_x, -offset_y)

    painter.fillRect(QRectF(0, 0, page_w, page_h), QColor("#f2f5fa"))
    band_h = page_h * 0.40
    painter.fillRect(QRectF(0, 0, page_w, band_h), QColor("#16324f"))
    painter.fillRect(QRectF(0, band_h, page_w, page_h * 0.012), QColor("#2a6391"))

    if os.path.isfile(ICON_PATH):
        side = int(page_w * 0.15)
        pm = QPixmap(ICON_PATH).scaled(side, side, Qt.AspectRatioMode.KeepAspectRatio,
                                       Qt.TransformationMode.SmoothTransformation)
        cx, cy = page_w / 2, band_h * 0.29
        painter.setBrush(QColor("#20456f"))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawEllipse(QRectF(cx - side * 0.78, cy - side * 0.78,
                                   side * 1.56, side * 1.56))
        painter.drawPixmap(int(cx - pm.width() / 2), int(cy - pm.height() / 2), pm)

    title_font = QFont(CJK, 30)
    title_font.setBold(True)
    painter.setFont(title_font)
    painter.setPen(QColor("#ffffff"))
    title_h = painter.fontMetrics().height()
    ty = band_h * 0.56
    painter.drawText(QRectF(0, ty, page_w, title_h),
                     Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter,
                     "视力数据回填工具")

    painter.setFont(QFont(CJK, 13))
    sub_h = painter.fontMetrics().height()
    painter.setPen(QColor("#bcd4ea"))
    painter.drawText(QRectF(0, ty + title_h + page_h * 0.012, page_w, sub_h),
                     Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter,
                     "使用说明　%s" % VERSION)

    info = [("作者：%s" % AUTHOR, 13, True),
            ("适用系统：Windows 10 / 11", 12, False),
            ("匹配方式：姓名拼音 + 性别 + 出生日期（可选学籍号校验）", 12, False)]
    y = band_h + page_h * 0.11
    for text, size, bold in info:
        font = QFont(CJK, size)
        font.setBold(bold)
        painter.setFont(font)
        line_h = painter.fontMetrics().height()
        painter.setPen(QColor("#24303f"))
        painter.drawText(QRectF(0, y, page_w, line_h),
                         Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter, text)
        y += line_h + page_h * 0.028

    card_w, card_h = page_w * 0.74, page_h * 0.115
    card_x = (page_w - card_w) / 2
    card_y = page_h - card_h - page_h * 0.075
    painter.setBrush(QColor("#e8f1fb"))
    painter.setPen(QPen(QColor("#c9d8e8"), 1))
    painter.drawRoundedRect(QRectF(card_x, card_y, card_w, card_h), 8, 8)

    painter.setPen(QColor("#1f4a73"))
    painter.setFont(QFont(CJK, 10))
    painter.drawText(QRectF(card_x, card_y + card_h * 0.20, card_w, card_h * 0.28),
                     Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter,
                     "本说明包含软件界面截图、操作流程与使用注意事项")
    painter.setPen(QColor("#52627a"))
    painter.drawText(QRectF(card_x, card_y + card_h * 0.52, card_w, card_h * 0.28),
                     Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter,
                     "请在使用前仔细阅读「注意事项」章节")
    painter.restore()


def build_pdf():
    os.makedirs(OUT_DIR, exist_ok=True)
    writer = QPdfWriter(OUT_PDF)
    writer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
    writer.setPageMargins(QMarginsF(17, 15, 17, 13), QPageLayout.Unit.Millimeter)
    writer.setResolution(96)
    writer.setTitle("视力数据回填工具 使用说明 %s" % VERSION)
    writer.setCreator(AUTHOR)

    res = writer.resolution()
    content = writer.pageLayout().paintRectPixels(res)
    full = writer.pageLayout().fullRectPixels(res)
    page_w, page_h = content.width(), content.height()
    footer_h = int(res * 0.44)

    doc = QTextDocument()
    doc.setDefaultFont(QFont(CJK, 10))
    doc.setDocumentMargin(0)
    doc.setBaseUrl(QUrl.fromLocalFile(ASSETS + os.sep))
    doc.setTextWidth(page_w)
    doc.setHtml("<html><head><style>%s</style></head><body>%s</body></html>"
                % (CSS, build_html(page_w)))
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
                         "视力数据回填工具　使用说明　%s" % VERSION)
        painter.drawText(QRectF(page_w * 0.60, fy, page_w * 0.38, footer_h * 0.5),
                         Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                         "第 %d 页 / 共 %d 页" % (index + 2, total))

    painter.end()
    return total


def main():
    app = QApplication.instance() or QApplication(sys.argv)
    total = build_pdf()
    print("已生成：%s（共 %d 页）" % (OUT_PDF, total))
    app.quit()


if __name__ == "__main__":
    main()
