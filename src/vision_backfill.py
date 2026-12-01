# -*- coding: utf-8 -*-
"""
视力数据从数据表回填到信息表（PyQt 桌面工具）

安装依赖：
    pip install PyQt6 openpyxl pypinyin xlrd xlwt xlutils pyinstaller

打包单文件 exe：
    pyinstaller --onefile --windowed --collect-all pypinyin --collect-all xlrd --name 视力数据回填工具 vision_backfill.py
    （xlwt / xlutils 为源码中的直接 import，PyInstaller 会自动收集）

自检（不启动界面，验证核心逻辑）：
    python vision_backfill.py --selftest
"""

import os
import re
import sys
import difflib
import unicodedata
import traceback
from datetime import date, datetime

import xlwt
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string
from openpyxl.utils.datetime import from_excel, to_excel
from pypinyin import Style, lazy_pinyin
from xlutils.filter import XLRDReader, XLWTWriter, process

from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtGui import QIcon, QShortcut
from PyQt6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

APP_VERSION = "v5.0.2"
APP_ICON_NAME = "app.ico"


def resource_path(name):
    """定位内置资源（如 app.ico）。

    兼容三种布局：PyInstaller 解包目录（_MEIPASS）、资源与源码同目录、
    以及仓库布局（src/ 旁边的 assets/）。
    """
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        return os.path.join(meipass, name)
    here = os.path.dirname(os.path.abspath(__file__))
    candidates = (
        os.path.join(here, name),
        os.path.join(os.path.dirname(here), "assets", name),
        os.path.join(os.path.dirname(here), name),
    )
    for candidate in candidates:
        if os.path.isfile(candidate):
            return candidate
    return candidates[0]


def app_icon():
    path = resource_path(APP_ICON_NAME)
    return QIcon(path) if os.path.isfile(path) else QIcon()


SID_FIELD = "学籍号"
GENDER_FIELD = "性别"
VISION_FIELDS = [
    "左眼裸眼视力", "右眼裸眼视力",
    "左眼球镜", "右眼球镜",
    "左眼柱镜", "右眼柱镜",
    "左眼轴位", "右眼轴位",
]
DATA_FIELDS = [SID_FIELD, "姓名", "出生日期", GENDER_FIELD] + VISION_FIELDS
OK_FIELD = "是否为角膜塑形镜（OK镜）佩戴者"
INFO_FIELDS = DATA_FIELDS + ["备注", OK_FIELD]
OPTIONAL_INFO_FIELDS = {OK_FIELD, "备注"}
OK_DEFAULT = "否"

# 数据表工作表可选的「全部工作表（批量）」占位值
ALL_SHEETS = "__ALL_SHEETS__"
ALL_SHEETS_LABEL = "全部工作表（批量）"

TEXT_NOT_FOUND = "未查询到"
TEXT_CONFLICT = "同名同生日多条记录"
TEXT_INCOMPLETE = "信息不完整"

EXTRA_SHEET_NAME = "异常信息记录"
NOT_FOUND_SHEET_NAME = "信息表中未找到"
SID_SHEET_NAME = "学籍号问题"
REASON_COLUMN = "异常原因"
GROUP_COLUMN = "组号"
RESULT_COLUMN = "处理结果"
SOURCE_COLUMN = "来源工作表"
RESULT_WRITTEN = "已写入"
RESULT_NOT_WRITTEN = "未写入"
REASON_NOT_FOUND = "信息表中未找到"
REASON_NO_KEY = "姓名、出生日期或性别缺失，无法匹配"
REASON_NO_VISION = "同名同生日多条记录，无视力数据，已过滤"
REASON_NO_VISION_IMPORTED = "。有视力数据一条已记录"
REASON_VISION_INCOMPLETE = "视力数据不完整"
REASON_VISION_INCOMPLETE_IMPORTED = "；同名同生日另一条完整数据已写入"
REASON_DATA_CONFLICT = "同名同生日多条记录（数据表），未写入信息表"
REASON_INFO_CONFLICT = "同名同生日多行（信息表），未写入信息表"
REASON_BOTH_CONFLICT = "同名同生日多条记录（数据表与信息表），未写入信息表"
REASON_SID_MISMATCH = "学籍号与系统内不一致："
REASON_SID_MATCHED = "此条数据已匹配进，只是学籍号不一致："


# --------------------------------------------------------------------------- #
# 核心逻辑（与界面无关，便于测试）
# --------------------------------------------------------------------------- #
class DataRow(list):
    """数据表的一行；额外记录来源工作表，供批量模式下标注。"""

    __slots__ = ("sheet",)

    def __init__(self, values, sheet=""):
        super().__init__(values)
        self.sheet = sheet


def clean_part(value):
    """忽略大小写和空格：Unicode 标准化 -> 去所有空白 -> 小写。"""
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    return re.sub(r"\s+", "", text).strip().lower()


def name_key(value):
    """姓名 -> 默认拼音、全拼连写、无声调、全小写、去空格。"""
    text = unicodedata.normalize("NFKC", "" if value is None else str(value)).strip()
    if not text:
        return ""
    return clean_part("".join(lazy_pinyin(text, style=Style.NORMAL)))


def normalize_date(value):
    """把各种常见出生日期写法统一为 YYYY-MM-DD；无法解析时返回清洗后的原串。"""
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, bool):
        return clean_part(value)
    if isinstance(value, (int, float)):
        num = float(value)
        if 19000101 <= num <= 21001231:
            s = str(int(num))
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:8])).isoformat()
            except ValueError:
                return clean_part(value)
        if 1 <= num <= 2958465:
            try:
                return from_excel(num).date().isoformat()
            except Exception:
                return clean_part(value)
        return clean_part(value)

    s = unicodedata.normalize("NFKC", str(value)).strip()
    if re.fullmatch(r"\d{8}", s):
        try:
            return date(int(s[:4]), int(s[4:6]), int(s[6:8])).isoformat()
        except ValueError:
            pass
    s = re.sub(r"[年月日]", "-", s)
    m = re.search(r"(\d{4})\D{1,4}(\d{1,2})\D{1,4}(\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
        except ValueError:
            pass
    return clean_part(s)


GENDER_ALIASES = {
    "男": "M", "男性": "M", "男生": "M", "m": "M", "male": "M", "boy": "M", "1": "M",
    "女": "F", "女性": "F", "女生": "F", "f": "F", "female": "F", "girl": "F", "2": "F",
}


def gender_key(value):
    """性别归一化为 M/F；无法识别时保留清洗后的原值（忽略大小写和空格）。"""
    # .xls / 数值单元格读出来常是 1.0、2.0 这类浮点，先还原成整数写法再归一化
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = clean_part(value)
    if not text:
        return ""
    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    return GENDER_ALIASES.get(text, text)


def make_key(name_value, date_value, gender_value):
    """匹配键 = (姓名拼音, 出生日期, 性别)；任一为空则不参与匹配。"""
    nk = name_key(name_value)
    dk = clean_part(normalize_date(date_value))
    gk = gender_key(gender_value)
    if not nk or not dk or not gk:
        return None
    return (nk, dk, gk)


def cell_value(row_values, col_index):
    if col_index is None:
        return None
    idx = int(col_index) - 1
    return row_values[idx] if 0 <= idx < len(row_values) else None


def row_is_empty(row_values):
    return not any(v is not None and str(v).strip() != "" for v in row_values)


# --------------------------------------------------------------------------- #
# 文件读取层：同时支持 .xlsx 与 .xls
# --------------------------------------------------------------------------- #
def _get_xlrd():
    try:
        import xlrd
    except ImportError as exc:
        raise RuntimeError("读写 .xls 需要 xlrd / xlutils") from exc
    return xlrd


def _is_xls(path):
    return str(path).lower().endswith(".xls")


def sheet_names(path):
    if _is_xls(path):
        xlrd = _get_xlrd()
        book = xlrd.open_workbook(path)
        try:
            return list(book.sheet_names())
        finally:
            book.release_resources()
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _xls_cell_value(cell, datemode):
    xlrd = _get_xlrd()
    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return None
    if cell.ctype == xlrd.XL_CELL_DATE:
        try:
            return xlrd.xldate.xldate_as_datetime(cell.value, datemode)
        except Exception:
            return cell.value
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if cell.ctype == xlrd.XL_CELL_ERROR:
        return None
    return cell.value


def _xls_rows(path, sheet_name):
    xlrd = _get_xlrd()
    book = xlrd.open_workbook(path)
    try:
        try:
            sheet = book.sheet_by_name(sheet_name)
        except Exception as exc:
            raise ValueError("找不到工作表：" + sheet_name) from exc
        return [
            [_xls_cell_value(sheet.cell(r, c), book.datemode) for c in range(sheet.ncols)]
            for r in range(sheet.nrows)
        ]
    finally:
        book.release_resources()


def _expand_merged_grid(ws, max_row, max_col):
    """把合并单元格区域的所有格子填成左上角的值，返回 0 起始的二维列表。"""
    grid = [[ws.cell(row=r, column=c).value for c in range(1, max_col + 1)]
            for r in range(1, max_row + 1)]
    try:
        ranges = list(ws.merged_cells.ranges)
    except Exception:
        ranges = []
    for rng in ranges:
        top = ws.cell(row=rng.min_row, column=rng.min_col).value
        for r in range(rng.min_row, min(rng.max_row, max_row) + 1):
            for c in range(rng.min_col, min(rng.max_col, max_col) + 1):
                grid[r - 1][c - 1] = top
    return grid


def _xls_fill_horizontal(rows, header_row, header_rows):
    """xls 没有合并单元格信息，用「空格继承左侧非空值」近似合并效果（仅作用于表头行）。"""
    out = [list(row) for row in rows]
    for r in range(header_row - 1, min(len(out), header_row - 1 + header_rows)):
        carry = None
        for c in range(len(out[r])):
            if out[r][c] is None or str(out[r][c]).strip() == "":
                out[r][c] = carry
            else:
                carry = out[r][c]
    return out


def _header_hits(values):
    """该行能命中多少个已知字段，用于自动探测表头行。"""
    texts = ["" if v is None else str(v) for v in values]
    hits = 0
    for field in list(DATA_FIELDS) + [OK_FIELD]:
        best = 0.0
        for text in texts:
            if text.strip():
                best = max(best, fuzzy_score(field, text))
        if best >= 0.6:
            hits += 1
    return hits


def _is_sub_header_row(values):
    """判断是否为「右眼 / 左眼」这类第二级表头行。"""
    non_empty = [str(v).strip() for v in values if v is not None and str(v).strip()]
    if not non_empty:
        return False
    sides = sum(1 for text in non_empty if text in ("右眼", "左眼", "右", "左"))
    return sides >= max(2, len(non_empty) * 0.5)


def detect_header_row(path, sheet_name, max_scan=12):
    """自动探测表头：返回 (表头行号, 表头行数)。识别「标题行 + 两级表头」的常见模板。"""
    if _is_xls(path):
        rows = _xls_rows(path, sheet_name)
        grid = rows[:max_scan]
    else:
        wb = load_workbook(path, data_only=True)
        try:
            if sheet_name not in wb.sheetnames:
                raise ValueError("找不到工作表：" + sheet_name)
            ws = wb[sheet_name]
            grid = _expand_merged_grid(ws, min(ws.max_row, max_scan),
                                       min(ws.max_column, 80))
        finally:
            wb.close()
    best_row, best_hits = 1, -1
    for index, values in enumerate(grid, start=1):
        hits = _header_hits(values)
        if hits > best_hits:
            best_row, best_hits = index, hits
    if best_hits < 3:
        return 1, 1
    if best_row < len(grid):
        nxt = grid[best_row]
        if _is_sub_header_row(nxt) and not _is_sub_header_row(grid[best_row - 1]):
            return best_row, 2
    return best_row, 1


def _build_header(rows, header_row, header_rows):
    """取表头行；双行表头把上下两级拼成「右眼裸眼视力」这样的单列名。"""
    if len(rows) < header_row:
        return []
    top = list(rows[header_row - 1])
    if header_rows <= 1 or len(rows) < header_row + 1:
        return top
    bottom = list(rows[header_row])
    width = max(len(top), len(bottom))
    top += [None] * (width - len(top))
    bottom += [None] * (width - len(bottom))
    out = []
    for left, right in zip(top, bottom):
        a = "" if left is None else str(left).strip()
        b = "" if right is None else str(right).strip()
        if b and b != a:
            out.append((a + b) if a else b)
        else:
            out.append(a or b or None)
    return out


def _resolve_header_args(path, sheet_name, header_row, header_rows):
    """把「自动」解析成具体行号；返回 (表头行号, 表头行数)。"""
    auto = header_row in (None, 0, "auto", "")
    if auto:
        detected_row, detected_rows = detect_header_row(path, sheet_name)
        header_row = detected_row
        if header_rows in (None, 0, "auto", ""):
            header_rows = detected_rows
    header_row = max(1, int(header_row))
    header_rows = 1 if int(header_rows or 1) <= 1 else 2
    return header_row, header_rows


def _header_signature(header):
    """表头签名：忽略空格与大小写，用于批量校验各工作表结构是否一致。"""
    return tuple(_norm_col("" if value is None else str(value)) for value in header)


def _read_rows_from(path, sheet_name, start_row):
    """从指定行开始读非空数据行。

    这里刻意不用 read_only 模式：不少系统导出的表格内部 dimension 标记不准
    （例如只写着 A1），read_only 会据此只读到极少甚至 0 行，而普通模式按实际
    单元格遍历，不会漏数据。
    """
    start_row = max(1, int(start_row))
    if _is_xls(path):
        rows = _xls_rows(path, sheet_name)
        return [row for row in rows[start_row - 1:] if not row_is_empty(row)]
    wb = load_workbook(path, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError("找不到工作表：" + sheet_name)
        ws = wb[sheet_name]
        return [row for row in ws.iter_rows(min_row=start_row, values_only=True)
                if not row_is_empty(row)]
    finally:
        wb.close()


def read_header(path, sheet_name, header_row=1, header_rows=1):
    """读取表头。header_row 传 0/None/"auto" 时自动探测；header_rows 可传 2 表示双行表头。"""
    header_row, header_rows = _resolve_header_args(path, sheet_name, header_row, header_rows)
    if _is_xls(path):
        rows = _xls_fill_horizontal(_xls_rows(path, sheet_name), header_row, header_rows)
        return _build_header(rows, header_row, header_rows)
    wb = load_workbook(path, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError("找不到工作表：" + sheet_name)
        ws = wb[sheet_name]
        grid = _expand_merged_grid(ws, min(ws.max_row, header_row + header_rows - 1),
                                   min(ws.max_column, 80))
        return _build_header(grid, header_row, header_rows)
    finally:
        wb.close()


def read_table(path, sheet_name, header_row=1, header_rows=1):
    """返回 (表头, 非空数据行)，每行是值列表。"""
    header_row, header_rows = _resolve_header_args(path, sheet_name, header_row, header_rows)
    header = read_header(path, sheet_name, header_row, header_rows)
    return header, _read_rows_from(path, sheet_name, header_row + header_rows)


def read_info_rows(path, sheet_name, header_row=1, header_rows=1):
    """返回 [(Excel 行号, 值列表)]，用于匹配；不负责写出。"""
    header_row, header_rows = _resolve_header_args(path, sheet_name, header_row, header_rows)
    start_row = header_row + header_rows
    if _is_xls(path):
        rows = _xls_rows(path, sheet_name)
        return [(index + start_row, row) for index, row in enumerate(rows[start_row - 1:])
                if not row_is_empty(row)]
    wb = load_workbook(path, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError("找不到工作表：" + sheet_name)
        ws = wb[sheet_name]
        return [
            (row_no, row)
            for row_no, row in enumerate(ws.iter_rows(min_row=start_row, values_only=True),
                                         start=start_row)
            if not row_is_empty(row)
        ]
    finally:
        wb.close()


def resolve_output_format(config):
    """默认跟随信息表格式，也可由界面显式指定 xls / xlsx。"""
    choice = str(config.get("output_format", "auto")).lower()
    if choice in ("xls", "xlsx"):
        return choice
    return "xls" if _is_xls(config["info_path"]) else "xlsx"


class _SingleSheetReader(XLRDReader):
    """只把指定 sheet 复制进新 xls 工作簿，保留其样式与列宽。"""

    def __init__(self, wb, filename, sheet_name):
        super().__init__(wb, filename)
        self.sheet_name = sheet_name

    def __call__(self, first):
        first.start()
        for workbook, filename in self.get_workbooks():
            first.workbook(workbook, filename)
            sheet = workbook.sheet_by_name(self.sheet_name)
            first.sheet(sheet, sheet.name)
            for row_x in range(sheet.nrows):
                first.row(row_x, row_x)
                for col_x in range(sheet.row_len(row_x)):
                    first.cell(row_x, col_x, row_x, col_x)
            if getattr(workbook, "on_demand", False):
                try:
                    workbook.unload_sheet(workbook.sheet_names().index(self.sheet_name))
                except Exception:
                    pass
        first.finish()


def _style_from_openpyxl(cell):
    """openpyxl 样式转 xlwt 样式（常用属性）。"""
    style = xlwt.XFStyle()
    font = cell.font
    if font.name:
        style.font.name = font.name
    if font.sz:
        style.font.height = int(font.sz * 20)
    style.font.bold = bool(font.bold)
    style.font.italic = bool(font.italic)
    if cell.number_format and cell.number_format != "General":
        style.num_format_str = cell.number_format
    horizontal = getattr(cell.alignment, "horizontal", None)
    if horizontal in ("left", "center", "right"):
        style.alignment.horizont = horizontal
    vertical = getattr(cell.alignment, "vertical", None)
    if vertical in ("top", "center", "bottom"):
        style.alignment.vert = vertical
    if getattr(cell.alignment, "wrap_text", False):
        style.alignment.wrap = 1
    return style


def _write_xlwt_value(worksheet, row, col, value, style):
    if style is None:
        style = xlwt.Style.default_style
    if value is None or (isinstance(value, str) and value == ""):
        worksheet.write(row, col, None, style)
    elif isinstance(value, (datetime, date)):
        worksheet.write(row, col, value, style)
    elif isinstance(value, bool):
        worksheet.write(row, col, bool(value), style)
    elif isinstance(value, (int, float)):
        worksheet.write(row, col, value, style)
    else:
        worksheet.write(row, col, str(value), style)


def write_output_xlsx(config, changes):
    """基于原信息表工作簿修改，保留信息表样式；结果文件只含所选信息表一个 sheet。"""
    wb = load_workbook(config["info_path"], data_only=False)
    if config["info_sheet"] not in wb.sheetnames:
        raise ValueError("信息表中找不到所选工作表：" + config["info_sheet"])
    ws = wb[config["info_sheet"]]
    for row_no, col_index, value in changes:
        ws.cell(row=row_no, column=col_index).value = value

    for name in list(wb.sheetnames):
        if name != config["info_sheet"]:
            del wb[name]
    wb.save(config["output_path"])
    wb.close()


def write_output_xls(config, changes):
    """保留信息表格式写出 xls；源为 xls 时用 xlutils.copy 保样式。"""
    xlrd = _get_xlrd()
    rd_book = None
    style_map = {}
    if _is_xls(config["info_path"]):
        rd_book = xlrd.open_workbook(config["info_path"], formatting_info=True)
        writer = XLWTWriter()
        process(_SingleSheetReader(rd_book, "unknown.xls", config["info_sheet"]), writer)
        wb = writer.output[0][1]
        styles = writer.style_list
        worksheet = wb.get_sheet(0)
        source_sheet = rd_book.sheet_by_name(config["info_sheet"])
        for row_no, col_index, value in changes:
            r, c = row_no - 1, col_index - 1
            xf_index = source_sheet.cell(r, c).xf_index if r < source_sheet.nrows and c < source_sheet.ncols else None
            style = styles[xf_index] if xf_index is not None and xf_index < len(styles) else None
            _write_xlwt_value(worksheet, r, c, value, style)
    else:
        # xlsx -> xls：按原信息表逐格复制并尽量保留常用样式
        wb = xlwt.Workbook()
        sheet_name = (config["info_sheet"] or "信息")[:31]
        worksheet = wb.add_sheet(sheet_name, cell_overwrite_ok=True)
        source_wb = load_workbook(config["info_path"], data_only=False)
        try:
            source_ws = source_wb[config["info_sheet"]]
            for r, row in enumerate(source_ws.iter_rows()):
                for c, cell in enumerate(row):
                    style = _style_from_openpyxl(cell)
                    style_map[(r, c)] = style
                    _write_xlwt_value(worksheet, r, c, cell.value, style)
            for letter, dimension in source_ws.column_dimensions.items():
                try:
                    col_index = column_index_from_string(letter) - 1
                    if dimension.width:
                        worksheet.col(col_index).width = int(dimension.width * 256)
                except Exception:
                    pass
        finally:
            source_wb.close()
        for row_no, col_index, value in changes:
            _write_xlwt_value(worksheet, row_no - 1, col_index - 1, value, style_map.get((row_no - 1, col_index - 1)))

    wb.save(config["output_path"])
    if rd_book is not None:
        rd_book.release_resources()


def write_extra_xlsx(path, sheets):
    """异常文件写出为 xlsx；sheets 为 [(表名, 表头, 数据行), ...]。"""
    wb = Workbook()
    wb.remove(wb.active)
    for sheet_name, extra_header, extra_rows in sheets:
        ws = wb.create_sheet(sheet_name)
        ws.append(extra_header)
        for row in extra_rows:
            ws.append(row)
        for index, value in enumerate(extra_header, start=1):
            ws.column_dimensions[ws.cell(row=1, column=index).column_letter].width = min(
                42, max(12, len(str(value)) * 2 + 2)
            )
    wb.save(path)
    wb.close()


def write_extra_xls(path, sheets):
    """异常文件写出为 xls；sheets 为 [(表名, 表头, 数据行), ...]。"""
    wb = xlwt.Workbook()
    for sheet_name, extra_header, extra_rows in sheets:
        ws = wb.add_sheet(sheet_name)
        for col_index, value in enumerate(extra_header):
            _write_xlwt_value(ws, 0, col_index, value, None)
            ws.col(col_index).width = 256 * min(42, max(12, len(str(value)) * 2 + 2))
        for row_index, row in enumerate(extra_rows, start=1):
            for col_index, value in enumerate(row):
                _write_xlwt_value(ws, row_index, col_index, value, None)
    wb.save(path)


# --------------------------------------------------------------------------- #
# 列名模糊自动匹配（左右眼、球镜/柱镜/轴位等冲突项不会被错配）
# --------------------------------------------------------------------------- #
FIELD_ALIASES = {
    SID_FIELD: ["学籍号", "学号", "学籍号码", "学生学籍号", "studentid", "sid", "id"],
    "姓名": ["姓名", "名字", "学生姓名", "学生名字", "name"],
    "出生日期": ["出生日期", "出生年月日", "出生年月", "生日", "birth", "birthday", "dob"],
    GENDER_FIELD: ["性别", "性别代码", "gender", "sex", "男女"],
    "备注": ["备注", "说明", "附注", "remark", "note", "memo"],
    OK_FIELD: [
        OK_FIELD, "是否为角膜塑形镜OK镜佩戴者", "角膜塑形镜OK镜佩戴者",
        "OK镜佩戴者", "是否佩戴OK镜", "OK镜", "ok镜", "ortho-k", "orthokeratology",
    ],
}


def _norm_col(text):
    text = unicodedata.normalize("NFKC", str(text))
    return re.sub(r"[\s\u3000()（）\[\]【】:：/\\\-_.,，。]+", "", text).lower()


def _aliases_for(field):
    aliases = [field] + list(FIELD_ALIASES.get(field, []))
    if field and field[0] in ("左", "右"):
        aliases.extend([field[1:], field.replace("眼", "", 1), field[1:].replace("眼", "", 1)])
    return aliases


def _side(text):
    if "左" in text:
        return "左"
    if "右" in text:
        return "右"
    return None


def _metric(text):
    return {token for token in ("裸眼", "球镜", "柱镜", "轴位") if token in text}


def _field_compatible(field, column_text):
    side_field, side_col = _side(field), _side(column_text)
    if side_field and side_col and side_field != side_col:
        return False
    metric_field, metric_col = _metric(field), _metric(column_text)
    if metric_col and metric_field and metric_col.isdisjoint(metric_field):
        return False
    return True


def fuzzy_score(field, column_text):
    if not _field_compatible(field, column_text):
        return 0.0
    col = _norm_col(column_text)
    if not col:
        return 0.0
    best = 0.0
    for alias in _aliases_for(field):
        key = _norm_col(alias)
        if not key:
            continue
        if key == col:
            return 1.0
        if (len(key) >= 2 and key in col) or (len(col) >= 2 and col in key):
            best = max(best, 0.9)
        best = max(best, difflib.SequenceMatcher(None, key, col).ratio())
    return best


def auto_map_fields(fields, columns, combos=None):
    """columns 为 [(1 起始列号, 列名文本)]；返回 {字段: 列号}，可同时设置下拉框。"""
    candidates = {}
    for field in fields:
        scored = [(fuzzy_score(field, text), index) for index, text in columns]
        candidates[field] = sorted(
            [(score, index) for score, index in scored if score >= 0.55],
            key=lambda item: (-item[0], item[1]),
        )
    result = {}
    used = set()
    ordered_fields = sorted(
        fields,
        key=lambda field: candidates[field][0][0] if candidates[field] else -1,
        reverse=True,
    )
    for field in ordered_fields:
        for score, index in candidates[field]:
            if index in used:
                continue
            result[field] = index
            used.add(index)
            if combos is not None and field in combos:
                combos[field].setCurrentIndex(index)
            break
    return result


def run_backfill(config, progress=None):
    """执行回填，返回统计字典。config 中的列索引均为 1 起始。"""
    def emit(percent, message):
        if progress:
            progress(percent, message)

    emit(1, "正在读取工作表...")
    info_header_row = config.get("info_header_row", 1)
    info_header_rows = config.get("info_header_rows", 1)
    info_header = read_header(config["info_path"], config["info_sheet"],
                              info_header_row, info_header_rows)
    info_rows = read_info_rows(config["info_path"], config["info_sheet"],
                               info_header_row, info_header_rows)

    data_header_row = config.get("data_header_row", 1)
    data_header_rows = config.get("data_header_rows", 1)
    data_sheets = [name for name in (config.get("data_sheets")
                                     or [config.get("data_sheet", "")]) if name]
    if not data_sheets or data_sheets == [ALL_SHEETS]:
        data_sheets = sheet_names(config["data_path"])
    data_header = []
    data_rows = []
    for sheet_name in data_sheets:
        header, rows = read_table(config["data_path"], sheet_name,
                                  data_header_row, data_header_rows)
        if not data_header:
            data_header = header
        elif rows and _header_signature(header) != _header_signature(data_header):
            # 批量时表头不一致会导致列错位，宁可报错也不静默写错
            raise ValueError(
                "工作表「%s」的表头与其他工作表不一致，批量处理会错位。"
                "请单独处理该工作表，或统一模板后重试。" % sheet_name
            )
        for values in rows:
            data_rows.append(DataRow(values, sheet_name))
    batch_mode = len(data_sheets) > 1
    if not data_rows:
        raise ValueError(
            "数据表没有读到任何数据行，无法回填。请依次检查：\n"
            "①「表头」是否选对——可改选具体行号，或勾选「表头占两行」；\n"
            "② 所选工作表里是否真的有学生数据（可先只选一个工作表试跑）；\n"
            "③ 若表格中间还有别的标题行，请手动指定表头所在行。"
        )
    data_map = dict(config["data_map"])
    info_map = dict(config["info_map"])
    # 未显式指定开关时，按是否同时映射了学籍号自动判断（兼容旧调用）
    if "use_sid" in config:
        use_sid = bool(config["use_sid"])
    else:
        use_sid = SID_FIELD in data_map and SID_FIELD in info_map
    # 未启用学籍号匹配时，强制忽略学籍号字段（即使调用方误传）
    if not use_sid:
        data_map.pop(SID_FIELD, None)
        info_map.pop(SID_FIELD, None)
    emit(8, "数据表读取 %d 行" % len(data_rows))
    emit(15, "信息表读取 %d 行" % len(info_rows))

    def vision_count(row):
        """统计该行 8 个视力字段中「有值」的项数。"""
        count = 0
        for field in VISION_FIELDS:
            value = cell_value(row, data_map[field])
            if value is not None and str(value).strip() != "":
                count += 1
        return count

    def has_vision(row):
        return vision_count(row) > 0

    def triple_of(row, mapping):
        return make_key(
            cell_value(row, mapping["姓名"]),
            cell_value(row, mapping["出生日期"]),
            cell_value(row, mapping[GENDER_FIELD]),
        )

    def sid_of(row, mapping):
        value = cell_value(row, mapping.get(SID_FIELD))
        if value is None:
            return ""
        if isinstance(value, bool):
            return clean_part(value)
        if isinstance(value, float) and value.is_integer():
            return clean_part(int(value))
        return clean_part(value)

    data_groups = {}
    data_sid_rows = {}
    for row in data_rows:
        key = triple_of(row, data_map)
        if key is not None:
            data_groups.setdefault(key, []).append(row)
        sid = sid_of(row, data_map)
        if sid:
            data_sid_rows.setdefault(sid, []).append(row)

    # 同名同生日同性别、或同学籍号的多条记录：无视力数据的行直接过滤，
    # 不参与冲突判断，但仍列入异常信息记录，便于人工核对。
    no_vision_rows = set()
    for rows in list(data_groups.values()) + list(data_sid_rows.values()):
        if len(rows) > 1:
            for row in rows:
                if not has_vision(row):
                    no_vision_rows.add(id(row))
    # 视力数据不完整的行（8 项视力没有全部有值，含一项都没有的）：不作为数据源，
    # 不写入信息表，记入异常信息表并在信息表备注列标注「信息不完整」。
    incomplete_rows = set()
    incomplete_counts = {}
    for row in data_rows:
        count = vision_count(row)
        if count < len(VISION_FIELDS):
            incomplete_rows.add(id(row))
            incomplete_counts[id(row)] = count
    excluded_rows = no_vision_rows | incomplete_rows
    usable_groups = {
        key: [row for row in rows if id(row) not in excluded_rows]
        for key, rows in data_groups.items()
    }
    usable_groups = {key: rows for key, rows in usable_groups.items() if rows}
    usable_sid_rows = {
        sid: [row for row in rows if id(row) not in excluded_rows]
        for sid, rows in data_sid_rows.items()
    }
    usable_sid_rows = {sid: rows for sid, rows in usable_sid_rows.items() if rows}

    info_groups = {}
    info_sid_rows = {}
    info_triples = {}
    for row_no, row in info_rows:
        key = triple_of(row, info_map)
        info_triples[row_no] = key
        if key is not None:
            info_groups.setdefault(key, []).append(row_no)
        sid = sid_of(row, info_map)
        if sid:
            info_sid_rows.setdefault(sid, []).append(row_no)
    emit(25, "正在建立匹配索引...")

    # 逐条数据表行决策：学籍号校验一致 -> 学籍号匹配；有问题 -> 记异常并退化三要素；
    # 学籍号为空或信息表无此学籍号 -> 不记异常，直接退化三要素。
    decisions = {}
    for row in data_rows:
        sid = sid_of(row, data_map)
        key = triple_of(row, data_map)
        decision = {
            "sid": sid, "key": key, "mode": "triple",
            "reason_kind": None, "detail": "", "targets": [],
            "data_dup": False, "info_dup": False,
        }
        if sid:
            d_triples = {triple_of(item, data_map) for item in data_sid_rows.get(sid, [])}
            d_triples.discard(None)
            i_triples = {info_triples[rn] for rn in info_sid_rows.get(sid, [])}
            i_triples.discard(None)
            if len(d_triples) > 1 or len(i_triples) > 1:
                decision["reason_kind"] = "multi"
                decision["detail"] = "同学籍号对应多人：数据表 %d 种/信息表 %d 种" % (
                    len(d_triples), len(i_triples)
                )
            elif info_sid_rows.get(sid) and d_triples and i_triples:
                d = next(iter(d_triples))
                i = next(iter(i_triples))
                if d == i:
                    decision["mode"] = "sid"
                else:
                    diffs = []
                    if d[0] != i[0]:
                        diffs.append("姓名拼音不一致")
                    if d[2] != i[2]:
                        diffs.append("性别不一致")
                    if d[1] != i[1]:
                        diffs.append("出生日期不一致")
                    decision["reason_kind"] = "mismatch"
                    decision["detail"] = "、".join(diffs)
        if decision["mode"] == "sid" and id(row) in excluded_rows:
            # 学籍号校验通过但被过滤（无视力数据 / 视力数据不完整）的行同样不作为数据源
            decision["targets"] = []
        elif decision["mode"] == "sid":
            decision["targets"] = list(info_sid_rows.get(sid, []))
            decision["data_dup"] = len(usable_sid_rows.get(sid, [])) > 1
            decision["info_dup"] = len(info_sid_rows.get(sid, [])) > 1
        elif id(row) not in excluded_rows and key is not None:
            decision["targets"] = list(info_groups.get(key, []))
            decision["data_dup"] = len(usable_groups.get(key, [])) > 1
            decision["info_dup"] = len(info_groups.get(key, [])) > 1
        decisions[id(row)] = decision

    info_sources = {}
    for row in data_rows:
        for row_no in decisions[id(row)]["targets"]:
            info_sources.setdefault(row_no, []).append(row)

    # 数据表中存在、但视力数据不完整的三要素 / 学籍号：
    # 信息表对应行若最终没有写入数据，备注列标注「信息不完整」而非「未查询到」。
    incomplete_triples = set()
    incomplete_sids = set()
    for row in data_rows:
        if id(row) in incomplete_rows:
            key = triple_of(row, data_map)
            if key is not None:
                incomplete_triples.add(key)
            sid = sid_of(row, data_map)
            if sid:
                incomplete_sids.add(sid)
    info_conflict_rows = set()
    for rows in info_groups.values():
        if len(rows) > 1:
            info_conflict_rows.update(rows)
    for rows in info_sid_rows.values():
        if len(rows) > 1:
            info_conflict_rows.update(rows)

    stats = {
        "info_rows": len(info_rows),
        "data_rows": len(data_rows),
        "data_sheets": len(data_sheets),
        "batch_mode": batch_mode,
        "matched": 0,
        "sid_matched": 0,
        "unmatched_info": 0,
        "conflict_rows": 0,
        "conflict_keys": 0,
        "ok_filled": 0,
        "extra_rows": 0,
        "extra_unmatched": 0,
        "extra_data_conflict": 0,
        "extra_info_conflict": 0,
        "extra_both_conflict": 0,
        "extra_no_key": 0,
        "extra_no_vision": 0,
        "extra_vision_incomplete": 0,
        "info_incomplete": 0,
        "extra_sid_mismatch": 0,
        "extra_sid_multi": 0,
        "extra_sid_matched": 0,
    }
    conflict_keys = set()
    data_conflict_keys = set()
    info_conflict_keys = set()
    filled_sources = {}
    changes = []
    # 备注列可选：未映射时不写备注（异常信息仍完整记录在异常表里）
    remark_col = info_map.get("备注")
    total = max(1, len(info_rows))
    step = max(1, total // 100)

    for index, (row_no, row) in enumerate(info_rows, start=1):
        sources = info_sources.get(row_no, [])
        if sources:
            data_dup = len(sources) > 1 or any(decisions[id(s)]["data_dup"] for s in sources)
            info_dup = row_no in info_conflict_rows
            if data_dup or info_dup:
                for source in sources:
                    conflict_keys.add(id(source))
                    source_decision = decisions[id(source)]
                    if source_decision["data_dup"]:
                        data_conflict_keys.add(id(source))
                    if source_decision["info_dup"]:
                        info_conflict_keys.add(id(source))
                for field in VISION_FIELDS:
                    changes.append((row_no, info_map[field], None))
                if remark_col:
                    changes.append((row_no, remark_col, TEXT_CONFLICT))
                stats["conflict_rows"] += 1
            else:
                source_row = sources[0]
                for field in VISION_FIELDS:
                    changes.append((row_no, info_map[field], cell_value(source_row, data_map[field])))
                filled_sources.setdefault(id(source_row), []).append(row_no)
                if decisions[id(source_row)]["mode"] == "sid":
                    stats["sid_matched"] += 1
                stats["matched"] += 1
        else:
            # 数据表里有这个人，但视力数据不完整 -> 备注标注信息不完整
            info_sid = sid_of(row, info_map)
            if info_triples.get(row_no) in incomplete_triples or (
                info_sid and info_sid in incomplete_sids
            ):
                if remark_col:
                    changes.append((row_no, remark_col, TEXT_INCOMPLETE))
                stats["info_incomplete"] += 1
            else:
                if remark_col:
                    changes.append((row_no, remark_col, TEXT_NOT_FOUND))
                stats["unmatched_info"] += 1

        if index % step == 0:
            emit(25 + int(55 * index / total), "处理信息表 %d / %d 行" % (index, total))

    # OK 镜佩戴者：凡最终有视力数据的信息表行，默认填写「否」。
    # 只在该列已配置映射时写入；冲突行视力已留白，不写入。
    ok_col = info_map.get(OK_FIELD)
    if ok_col:
        final_values = {}
        for row_no, col_index, value in changes:
            final_values[(row_no, col_index)] = value
        for row_no, row in info_rows:
            has_vision = False
            for field in VISION_FIELDS:
                col = info_map[field]
                value = final_values.get((row_no, col), cell_value(row, col))
                if value is not None and str(value).strip() != "":
                    has_vision = True
                    break
            if has_vision:
                changes.append((row_no, int(ok_col), OK_DEFAULT))
                stats["ok_filled"] += 1

    # 异常信息记录：学籍号校验异常、信息表查无此人、关键字段缺失无法匹配、
    # 无视力数据被过滤，以及因冲突而未写入信息表的数据表行。
    # 学籍号异常的行若最终通过三要素成功回填，原因改写为「已匹配进，只是学籍号不一致」。
    extra_entries = []
    for row in data_rows:
        decision = decisions[id(row)]
        key = decision["key"]
        reason = None
        if decision["reason_kind"]:
            if decision["reason_kind"] == "multi":
                stats["extra_sid_multi"] += 1
            else:
                stats["extra_sid_mismatch"] += 1
            if id(row) in filled_sources:
                reason = REASON_SID_MATCHED + decision["detail"]
                stats["extra_sid_matched"] += 1
            elif decision["reason_kind"] == "mismatch":
                reason = REASON_SID_MISMATCH + decision["detail"]
            else:
                reason = decision["detail"]
            # 学籍号有问题且视力数据不完整时，把不完整也一并说明
            if id(row) in incomplete_rows:
                reason += "；%s（8 项中仅 %d 项有值）" % (
                    REASON_VISION_INCOMPLETE, incomplete_counts[id(row)]
                )
                stats["extra_vision_incomplete"] += 1
        elif key is None:
            reason = REASON_NO_KEY
            stats["extra_no_key"] += 1
        elif id(row) in no_vision_rows:
            reason = REASON_NO_VISION
            stats["extra_no_vision"] += 1
        elif id(row) in incomplete_rows:
            count = incomplete_counts[id(row)]
            if count == 0:
                reason = "%s：数据表 8 项视力均无数据，未导入" % REASON_VISION_INCOMPLETE
            else:
                reason = "%s：数据表 8 项视力中仅 %d 项有值（缺 %d 项），未导入" % (
                    REASON_VISION_INCOMPLETE, count, len(VISION_FIELDS) - count
                )
            stats["extra_vision_incomplete"] += 1
        elif not decision["targets"]:
            reason = REASON_NOT_FOUND
            stats["extra_unmatched"] += 1
        elif id(row) in conflict_keys:
            if id(row) in data_conflict_keys and id(row) in info_conflict_keys:
                reason = REASON_BOTH_CONFLICT
                stats["extra_both_conflict"] += 1
            elif id(row) in data_conflict_keys:
                reason = REASON_DATA_CONFLICT
                stats["extra_data_conflict"] += 1
            else:
                reason = REASON_INFO_CONFLICT
                stats["extra_info_conflict"] += 1
        else:
            continue
        if decision["reason_kind"]:
            category = "sid"
        elif reason in (REASON_NOT_FOUND, REASON_NO_KEY):
            category = "not_found"
        else:
            category = "data"
        extra_entries.append((category, reason, row))
    stats["extra_rows"] = len(extra_entries)

    # 按三要素统计全量数据表行中成功导入的行（成功导入的行本身不进异常表，
    # 因此不能只看异常行），用于判断被过滤行是否"同组另一条有效数据已导入"。
    imported_by_triple = set()
    for row in data_rows:
        if id(row) in filled_sources:
            key = triple_of(row, data_map)
            if key is not None:
                imported_by_triple.add(key)

    def build_sheet_rows(entries):
        """按三要素分组排序：同组相邻，组内保持原顺序，组间按首次出现顺序。"""
        grouped = {}
        group_order = []
        for category, reason, row in entries:
            key = triple_of(row, data_map)
            group_key = key if key is not None else ("__no_key__", id(row))
            if group_key not in grouped:
                grouped[group_key] = []
                group_order.append(group_key)
            grouped[group_key].append((reason, row))
        rows = []
        for group_index, group_key in enumerate(group_order, start=1):
            group_label = "G%d" % group_index
            group_imported = group_key in imported_by_triple
            for reason, row in grouped[group_key]:
                result = RESULT_WRITTEN if id(row) in filled_sources else RESULT_NOT_WRITTEN
                if group_imported:
                    if reason == REASON_NO_VISION:
                        reason = REASON_NO_VISION + REASON_NO_VISION_IMPORTED
                    elif reason.startswith(REASON_VISION_INCOMPLETE):
                        reason = reason + REASON_VISION_INCOMPLETE_IMPORTED
                rows.append((reason, group_label, result, row))
        return rows

    data_entries = [item for item in extra_entries if item[0] == "data"]
    not_found_entries = [item for item in extra_entries if item[0] == "not_found"]
    sid_entries = [item for item in extra_entries if item[0] == "sid"]
    ordered_sheets = [
        (EXTRA_SHEET_NAME, build_sheet_rows(data_entries)),
        (NOT_FOUND_SHEET_NAME, build_sheet_rows(not_found_entries)),
        (SID_SHEET_NAME, build_sheet_rows(sid_entries)),
    ]
    emit(82, "正在生成异常信息记录列表...")

    info_col_to_field = {info_map[field]: field for field in INFO_FIELDS if field in info_map}
    info_vision_fields = []
    for col in range(1, len(info_header) + 1):
        field = info_col_to_field.get(col)
        if field in VISION_FIELDS and field not in info_vision_fields:
            info_vision_fields.append(field)
    vision_cols = [data_map[field] for field in info_vision_fields]
    for field in VISION_FIELDS:
        if data_map[field] not in vision_cols:
            vision_cols.append(data_map[field])
    ordered_cols = [col for col in range(1, len(data_header) + 1) if col not in vision_cols]
    ordered_cols.extend(vision_cols)

    # 异常表里「是否为角膜塑形镜（OK镜）佩戴者」列统一移到最后
    ok_cols = []
    for col in ordered_cols:
        header_text = str(cell_value(data_header, col) or "")
        if fuzzy_score(OK_FIELD, header_text) >= 0.9:
            ok_cols.append(col)
    if ok_cols:
        ordered_cols = [col for col in ordered_cols if col not in ok_cols] + ok_cols

    extra_header = [REASON_COLUMN, GROUP_COLUMN, RESULT_COLUMN]
    if batch_mode:
        # 批量处理多个工作表时，标注每行来自哪个 sheet，便于核对
        extra_header.append(SOURCE_COLUMN)
    for col in ordered_cols:
        value = cell_value(data_header, col)
        extra_header.append(value if value is not None else "列%d" % col)
    extra_sheets = []
    for sheet_name, sheet_rows in ordered_sheets:
        extra_sheets.append((
            sheet_name,
            list(extra_header),
            [
                [reason, group_label, result]
                + ([getattr(row, "sheet", "")] if batch_mode else [])
                + [cell_value(row, col) for col in ordered_cols]
                for reason, group_label, result, row in sheet_rows
            ],
        ))

    output_format = resolve_output_format(config)
    base, _ = os.path.splitext(config["output_path"])
    output_path = base + "." + output_format
    extra_path = str(config.get("extra_output_path") or "").strip()
    if extra_path:
        extra_base, _ = os.path.splitext(extra_path)
        extra_path = extra_base + "." + output_format
    else:
        extra_path = base + "_异常信息记录." + output_format
    if os.path.abspath(extra_path) == os.path.abspath(output_path):
        extra_path = base + "_异常信息记录." + output_format
    for path in (output_path, extra_path):
        out_dir = os.path.dirname(os.path.abspath(path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)

    write_config = dict(config)
    write_config["output_path"] = output_path
    emit(90, "正在写出信息表结果...")
    if output_format == "xls":
        write_output_xls(write_config, changes)
    else:
        write_output_xlsx(write_config, changes)
    emit(96, "正在写出异常信息记录...")
    if output_format == "xls":
        write_extra_xls(extra_path, extra_sheets)
    else:
        write_extra_xlsx(extra_path, extra_sheets)

    stats["conflict_keys"] = len(conflict_keys)
    stats["extra_data_rows"] = len(data_entries)
    stats["extra_not_found_rows"] = len(not_found_entries)
    stats["extra_sid_rows"] = len(sid_entries)
    stats["output"] = output_path
    stats["extra_output"] = extra_path
    stats["output_format"] = output_format
    stats["info_sheet"] = config["info_sheet"]
    emit(100, "处理完成")
    return stats


# --------------------------------------------------------------------------- #
# 界面
# --------------------------------------------------------------------------- #
class TablePanel(QGroupBox):
    """单个表的文件选择、sheet 选择与字段映射区（双列紧凑布局）。"""

    def __init__(self, title, fields, object_name, optional=(), note="", batch=False):
        super().__init__(title)
        self.setObjectName(object_name)
        self.fields = list(fields)
        self.optional = set(optional)
        self.disabled_fields = set()
        self.batch = batch
        self.path_edit = QLineEdit()
        self.path_edit.setReadOnly(True)
        self.path_edit.setPlaceholderText("尚未选择 .xls / .xlsx 文件")
        browse_btn = QPushButton("浏览文件")
        browse_btn.clicked.connect(self.choose_file)

        self.sheet_combo = QComboBox()
        self.sheet_combo.currentIndexChanged.connect(self._refresh_columns)

        self.header_row_combo = QComboBox()
        self.header_row_combo.addItem("自动识别表头", 0)
        for number in (1, 2, 3, 4):
            self.header_row_combo.addItem("第 %d 行" % number, number)
        self.header_row_combo.currentIndexChanged.connect(self._refresh_columns)

        self.header_multi_check = QCheckBox("表头占两行")
        self.header_multi_check.setToolTip(
            "适用于「裸眼视力」横跨「右眼 / 左眼」这类两级表头；勾选后自动拼接成单列名"
        )
        self.header_multi_check.stateChanged.connect(self._refresh_columns)

        self.mapping_combos = {}
        self.field_labels = {}

        def make_combo(field):
            combo = QComboBox()
            combo.addItem("（不选择）", None)
            self.mapping_combos[field] = combo
            return combo

        # 学籍号单独一行，便于整体显示/隐藏且不影响其余字段的网格排布
        self.sid_widget = None
        if SID_FIELD in fields:
            sid_label = QLabel(SID_FIELD)
            sid_label.setProperty("class", "fieldLabel")
            sid_label.setObjectName("sidLabel")
            sid_combo = make_combo(SID_FIELD)
            sid_combo.setObjectName("sidCombo")
            self.field_labels[SID_FIELD] = sid_label
            self.sid_widget = QWidget()
            sid_row = QHBoxLayout(self.sid_widget)
            sid_row.setContentsMargins(0, 0, 0, 0)
            sid_row.setSpacing(10)
            sid_row.addWidget(sid_label)
            sid_row.addWidget(sid_combo, 1)
            tag = QLabel("学籍号匹配")
            tag.setObjectName("sidTag")
            sid_row.addWidget(tag)

        grid_fields = [f for f in fields if f != SID_FIELD]
        self.grid = QGridLayout()
        self.grid.setHorizontalSpacing(14)
        self.grid.setVerticalSpacing(8)
        self.grid.setColumnStretch(1, 1)
        self.grid.setColumnStretch(3, 1)
        for index, field in enumerate(grid_fields):
            row, column = divmod(index, 2)
            label = QLabel(field)
            label.setProperty("class", "fieldLabel")
            combo = make_combo(field)
            self.grid.addWidget(label, row, column * 2)
            self.grid.addWidget(combo, row, column * 2 + 1)
            self.field_labels[field] = label

        file_row = QHBoxLayout()
        file_row.addWidget(QLabel("文件："))
        file_row.addWidget(self.path_edit, 1)
        file_row.addWidget(browse_btn)
        sheet_row = QHBoxLayout()
        sheet_row.addWidget(QLabel("工作表："))
        sheet_row.addWidget(self.sheet_combo, 1)
        header_row = QHBoxLayout()
        header_row.addWidget(QLabel("表头："))
        header_row.addWidget(self.header_row_combo, 1)
        header_row.addWidget(self.header_multi_check)

        separator = QFrame()
        separator.setFrameShape(QFrame.Shape.HLine)
        separator.setStyleSheet("color:#dce4ef;")

        layout = QVBoxLayout(self)
        layout.setSpacing(9)
        layout.addLayout(file_row)
        layout.addLayout(sheet_row)
        layout.addLayout(header_row)
        layout.addWidget(separator)
        if self.sid_widget is not None:
            layout.addWidget(self.sid_widget)
        layout.addLayout(self.grid)
        layout.addStretch(1)
        if note:
            note_label = QLabel(note)
            note_label.setObjectName("panelNote")
            note_label.setWordWrap(True)
            layout.addWidget(note_label)

    def choose_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择%s文件" % self.title(), "", "Excel 文件 (*.xlsx *.xls)"
        )
        if not path:
            return
        try:
            names = sheet_names(path)
        except Exception as exc:
            QMessageBox.critical(self, "打开失败", str(exc))
            return
        if not names:
            QMessageBox.warning(self, "提示", "该文件没有工作表。")
            return
        self.path_edit.setText(path)
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.addItems(names)
        multi = self.batch and len(names) > 1
        if multi:
            self.sheet_combo.addItem(ALL_SHEETS_LABEL, ALL_SHEETS)
            # 数据表默认「全部工作表」，按年级拆分的工作簿一次就能处理
            self.sheet_combo.setCurrentIndex(self.sheet_combo.count() - 1)
        else:
            self.sheet_combo.setCurrentIndex(0)
        self.sheet_combo.blockSignals(False)
        self._refresh_columns()

        if multi:
            answer = QMessageBox.question(
                self, "确认处理范围",
                "该数据表共有 %d 个工作表。\n\n"
                "已默认选择「全部工作表（批量）」：将依次从这 %d 个工作表中提取数据，"
                "合并后回填到同一张信息表。\n\n"
                "是否从全部 %d 个工作表中提取？\n"
                "（选择「No」则只处理第一个工作表「%s」）"
                % (len(names), len(names), len(names), names[0]),
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes,
            )
            if answer != QMessageBox.StandardButton.Yes:
                self.sheet_combo.blockSignals(True)
                self.sheet_combo.setCurrentIndex(0)
                self.sheet_combo.blockSignals(False)
                self._refresh_columns()

    def header_settings(self):
        """返回 (表头行号, 表头行数)；行号 0 表示自动识别。"""
        row = self.header_row_combo.currentData()
        if self.header_multi_check.isChecked():
            return row, 2
        return row, (0 if row == 0 else 1)

    def current_sheets(self):
        """返回参与处理的工作表名列表。"""
        if self.sheet_combo.currentData() == ALL_SHEETS:
            return [ALL_SHEETS]
        text = self.sheet_combo.currentText()
        return [text] if text else []

    def resolved_sheet_name(self):
        """当前用于读取列名的工作表；批量模式取第一个工作表。"""
        if self.sheet_combo.currentData() == ALL_SHEETS:
            try:
                names = sheet_names(self.path_edit.text().strip())
            except Exception:
                names = []
            return names[0] if names else ""
        return self.sheet_combo.currentText()

    def _refresh_columns(self):
        for combo in self.mapping_combos.values():
            combo.clear()
            combo.addItem("（不选择）", None)

        path = self.path_edit.text().strip()
        if not path or self.sheet_combo.currentIndex() < 0:
            return
        sheet = self.resolved_sheet_name()
        if not sheet:
            return
        header_row, header_rows = self.header_settings()
        try:
            header = read_header(path, sheet, header_row, header_rows)
        except Exception as exc:
            QMessageBox.warning(self, "读取列名失败", str(exc))
            return

        columns = []
        for index, name in enumerate(header, start=1):
            text = str(name) if name is not None else "列%d" % index
            columns.append((index, text))
            for combo in self.mapping_combos.values():
                combo.addItem(text, index)

        active_fields = [f for f in self.fields if f not in self.disabled_fields]
        auto_map_fields(active_fields, columns, self.mapping_combos)

    def set_field_enabled(self, field, enabled):
        """显示/隐藏某个字段的映射项；隐藏时该字段不参与校验与匹配。"""
        if field not in self.mapping_combos:
            return
        if enabled:
            self.disabled_fields.discard(field)
        else:
            self.disabled_fields.add(field)
        if field == SID_FIELD and self.sid_widget is not None:
            self.sid_widget.setVisible(enabled)
            return
        label = self.field_labels[field]
        combo = self.mapping_combos[field]
        label.setVisible(enabled)
        combo.setVisible(enabled)

    def mapping(self):
        result = {}
        for field in self.fields:
            if field in self.disabled_fields:
                continue
            index = self.mapping_combos[field].currentData()
            if index is None:
                if field in self.optional:
                    continue
                raise ValueError("请为【%s】配置字段：%s" % (self.title(), field))
            result[field] = int(index)
        if len(set(result.values())) != len(result):
            raise ValueError("【%s】中不同字段不能映射到同一列。" % self.title())
        return result


class BackfillThread(QThread):
    progress = pyqtSignal(int, str)
    succeeded = pyqtSignal(dict)
    failed = pyqtSignal(str)

    def __init__(self, config, parent=None):
        super().__init__(parent)
        self.config = config

    def run(self):
        try:
            stats = run_backfill(self.config, self._emit_progress)
            self.succeeded.emit(stats)
        except Exception:
            self.failed.emit(traceback.format_exc())

    def _emit_progress(self, percent, message):
        self.progress.emit(percent, message)


APP_QSS = """
QWidget { font-family: "Microsoft YaHei UI", "Microsoft YaHei", "SimHei",
          "Noto Sans CJK SC", sans-serif; font-size: 13px; color: #24303f; }
QMainWindow, QWidget#root { background: #f2f5fa; }
QFrame#header { background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                stop:0 #16324f, stop:0.55 #1f4a73, stop:1 #2a6391); border: none; }
QLabel#appTitle { color: #ffffff; font-size: 24px; font-weight: bold;
                  letter-spacing: 1px; }
QLabel#subTitle { color: #bcd4ea; font-size: 12px; }
QLabel#authorLabel { color: #dbe8f5; font-size: 12px; background: rgba(255,255,255,0.12);
                     border: 1px solid rgba(255,255,255,0.22); border-radius: 11px;
                     padding: 3px 12px; }
QLabel#versionLabel { color: #ffffff; font-size: 11px; font-weight: bold;
                      background: rgba(255,255,255,0.20); border-radius: 9px;
                      padding: 2px 9px; }
QPushButton#fullBtn { background: rgba(255,255,255,0.16); color: #ffffff;
                      border: 1px solid rgba(255,255,255,0.30); border-radius: 7px;
                      padding: 7px 15px; }
QPushButton#fullBtn:hover { background: rgba(255,255,255,0.28); }
QScrollArea { border: none; background: transparent; }
QGroupBox#dataPanel, QGroupBox#infoPanel { background: #ffffff;
        border: 1px solid #e2e9f2; border-radius: 12px;
        margin-top: 20px; padding: 18px 18px 14px 18px; }
QGroupBox#dataPanel { border-top: 3px solid #3b82f6; }
QGroupBox#infoPanel { border-top: 3px solid #10b981; }
QGroupBox::title { subcontrol-origin: margin; left: 18px; padding: 0 6px;
                   font-size: 15px; font-weight: bold; color: #16283d; }
QLabel.fieldLabel { color: #52627a; }
QLabel#sidLabel { color: #1d4ed8; font-weight: bold; }
QLabel#sidTag { color: #1d4ed8; background: #e8f1ff; border: 1px solid #c7ddff;
                border-radius: 9px; padding: 1px 8px; font-size: 11px; }
QLabel#panelNote { color: #155e75; background: #ecfeff; border: 1px solid #a5f3fc;
                   border-radius: 8px; padding: 9px 11px; font-size: 12px; }
QComboBox, QLineEdit { background: #ffffff; border: 1px solid #cfdae8;
                       border-radius: 7px; padding: 6px 9px; min-height: 22px;
                       selection-background-color: #2563eb; }
QComboBox:hover, QLineEdit:hover { border-color: #9db8d6; }
QComboBox:focus, QLineEdit:focus { border-color: #2563eb; }
QComboBox::drop-down { border: none; width: 20px; }
QComboBox QAbstractItemView { border: 1px solid #cfdae8; border-radius: 6px;
        background: #ffffff; selection-background-color: #e8f1ff;
        selection-color: #16283d; padding: 4px; outline: none; }
QPushButton { background: #f7fafd; border: 1px solid #cfdae8; border-radius: 7px;
              padding: 7px 14px; color: #33465e; }
QPushButton:hover { background: #eef5ff; border-color: #9db8d6; }
QPushButton:pressed { background: #e2eeff; }
QPushButton#runBtn { background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                     stop:0 #2f7cf6, stop:1 #1d5fd0); color: #ffffff;
                     font-size: 15px; font-weight: bold; padding: 11px 30px;
                     border: none; border-radius: 9px; }
QPushButton#runBtn:hover { background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                     stop:0 #3b88ff, stop:1 #2468dd); }
QPushButton#runBtn:pressed { background: #1a55bd; }
QPushButton#runBtn:disabled { background: #a9b7c9; color: #f2f6fa; }
QFrame#footer { background: #ffffff; border-top: 1px solid #e2e9f2; }
QLabel#footerLabel { color: #52627a; font-weight: bold; }
QLabel#statusLabel { color: #1f4a73; background: #eaf2fb; border-radius: 9px;
                     padding: 4px 12px; font-size: 12px; }
QProgressBar { border: none; border-radius: 7px; text-align: center;
               background: #e8eef7; min-height: 14px; font-size: 11px; color: #33465e; }
QProgressBar::chunk { background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                     stop:0 #3b82f6, stop:1 #22b8a6); border-radius: 7px; }
QFrame#optionCard { background: #ffffff; border: 1px solid #e2e9f2; border-radius: 10px; }
QCheckBox { color: #33465e; font-size: 13px; spacing: 9px; }
QCheckBox::indicator { width: 40px; height: 21px; border-radius: 11px;
                       background: #cfdae8; border: 1px solid #bccbdd; }
QCheckBox::indicator:checked { background: #2f7cf6; border-color: #2f7cf6; }
QCheckBox::indicator:hover { border-color: #8fb0d4; }
QLabel#optionHint { color: #7a8ba1; font-size: 12px; }
QToolTip { background: #1f4a73; color: #ffffff; border: none; padding: 5px 8px;
           border-radius: 5px; }
"""


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("视力数据回填工具  ·  作者：郗旺")
        icon = app_icon()
        if not icon.isNull():
            self.setWindowIcon(icon)
        self.setStyleSheet(APP_QSS)
        self.thread = None

        header = QFrame()
        header.setObjectName("header")
        head_layout = QHBoxLayout(header)
        head_layout.setContentsMargins(22, 12, 22, 12)
        title_box = QVBoxLayout()
        title_box.setSpacing(3)
        title_line = QHBoxLayout()
        title_line.setSpacing(10)
        app_title = QLabel("视力数据回填工具")
        app_title.setObjectName("appTitle")
        version_label = QLabel(APP_VERSION)
        version_label.setObjectName("versionLabel")
        title_line.addWidget(app_title)
        title_line.addWidget(version_label)
        title_line.addStretch(1)
        title_box.addLayout(title_line)
        self.subtitle = QLabel("数据表 → 信息表　|　姓名拼音 + 性别 + 生日匹配　|　导出保持信息表原格式")
        self.subtitle.setObjectName("subTitle")
        title_box.addWidget(self.subtitle)
        head_layout.addLayout(title_box)
        head_layout.addStretch(1)
        author = QLabel("作者：郗旺")
        author.setObjectName("authorLabel")
        head_layout.addWidget(author)
        self.full_btn = QPushButton("退出全屏 (F11)")
        self.full_btn.setObjectName("fullBtn")
        self.full_btn.clicked.connect(self.toggle_fullscreen)
        head_layout.addWidget(self.full_btn)
        QShortcut(Qt.Key.Key_F11, self, activated=self.toggle_fullscreen)

        self.data_panel = TablePanel("① 数据表（来源）", DATA_FIELDS, "dataPanel", batch=True)
        self.info_panel = TablePanel(
            "② 信息表（回填目标）", INFO_FIELDS, "infoPanel",
            optional=OPTIONAL_INFO_FIELDS,
            note="说明：是否为角膜塑形镜（OK镜）佩戴者默认填写否，请根据实际情况修改；"
                 "备注列可不映射，异常信息仍完整记录在异常表中。",
        )

        # 学籍号匹配开关：关闭时两表都不显示学籍号映射项，纯三要素匹配
        option_card = QFrame()
        option_card.setObjectName("optionCard")
        option_row = QHBoxLayout(option_card)
        option_row.setContentsMargins(16, 9, 16, 9)
        option_row.setSpacing(12)
        self.use_sid_check = QCheckBox("按学籍号匹配")
        self.use_sid_check.setChecked(False)
        self.use_sid_check.toggled.connect(self.on_use_sid_toggled)
        hint = QLabel("开启后两张表都必须配置「学籍号」列才可执行；关闭则仅按姓名拼音+性别+生日匹配。")
        hint.setObjectName("optionHint")
        option_row.addWidget(self.use_sid_check)
        option_row.addWidget(hint, 1)

        body = QHBoxLayout()
        body.setContentsMargins(16, 12, 16, 10)
        body.setSpacing(14)
        for panel in (self.data_panel, self.info_panel):
            area = QScrollArea()
            area.setWidgetResizable(True)
            area.setFrameShape(QFrame.Shape.NoFrame)
            area.setWidget(panel)
            body.addWidget(area)

        footer = QFrame()
        footer.setObjectName("footer")
        foot = QVBoxLayout(footer)
        foot.setContentsMargins(16, 10, 16, 12)
        foot.setSpacing(8)

        output_row = QHBoxLayout()
        self.format_combo = QComboBox()
        self.format_combo.addItems(["跟随信息表（默认）", "xls", "xlsx"])
        self.format_combo.currentIndexChanged.connect(self.on_format_changed)
        output_row.addWidget(QLabel("导出格式："))
        output_row.addWidget(self.format_combo)
        output_row.addSpacing(16)
        output_row.addWidget(QLabel("回填结果："))
        self.out_edit = QLineEdit()
        self.out_edit.setReadOnly(True)
        self.out_edit.setPlaceholderText("选择回填结果保存位置")
        output_row.addWidget(self.out_edit, 1)
        out_btn = QPushButton("选择...")
        out_btn.clicked.connect(self.choose_output)
        output_row.addWidget(out_btn)
        output_row.addSpacing(16)
        output_row.addWidget(QLabel("异常信息："))
        self.extra_edit = QLineEdit()
        self.extra_edit.setReadOnly(True)
        self.extra_edit.setPlaceholderText("自动填写，也可另行选择")
        output_row.addWidget(self.extra_edit, 1)
        extra_btn = QPushButton("选择...")
        extra_btn.clicked.connect(self.choose_extra)
        output_row.addWidget(extra_btn)

        action_row = QHBoxLayout()
        self.run_btn = QPushButton("开始回填")
        self.run_btn.setObjectName("runBtn")
        self.run_btn.clicked.connect(self.run)
        self.progress = QProgressBar()
        self.progress.setValue(0)
        self.status = QLabel("就绪")
        self.status.setMinimumWidth(180)
        action_row.addWidget(self.run_btn)
        action_row.addWidget(self.progress, 1)
        action_row.addWidget(self.status)
        foot.addLayout(output_row)
        foot.addLayout(action_row)

        middle = QVBoxLayout()
        middle.setContentsMargins(16, 12, 16, 0)
        middle.setSpacing(10)
        middle.addWidget(option_card)
        middle.addLayout(body, 1)
        middle_wrap = QWidget()
        middle_wrap.setLayout(middle)

        root = QVBoxLayout()
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        root.addWidget(header)
        root.addWidget(middle_wrap, 1)
        root.addWidget(footer)
        container = QWidget()
        container.setObjectName("root")
        container.setLayout(root)
        self.setCentralWidget(container)
        self.resize(1440, 900)
        self.on_use_sid_toggled(False)

    def _auto_map_sid(self, panel):
        """开启学籍号匹配时按列名自动选一次，不影响其他已选手动映射。"""
        path = panel.path_edit.text().strip()
        combo = panel.mapping_combos.get(SID_FIELD)
        if not path or combo is None or combo.currentData() is not None:
            return
        sheet = panel.resolved_sheet_name()
        if not sheet:
            return
        header_row, header_rows = panel.header_settings()
        try:
            header = read_header(path, sheet, header_row, header_rows)
        except Exception:
            return
        columns = [(i + 1, "列%d" % (i + 1) if x is None else str(x))
                   for i, x in enumerate(header)]
        got = auto_map_fields([SID_FIELD], columns)
        if SID_FIELD in got:
            index = combo.findData(got[SID_FIELD])
            if index >= 0:
                combo.setCurrentIndex(index)

    def on_use_sid_toggled(self, enabled):
        for panel in (self.data_panel, self.info_panel):
            panel.set_field_enabled(SID_FIELD, enabled)
            if enabled:
                self._auto_map_sid(panel)
        if enabled:
            self.subtitle.setText(
                "数据表 → 信息表　|　学籍号优先校验，否则姓名拼音 + 性别 + 生日匹配　|　导出保持信息表原格式"
            )
            self.status.setText("已开启学籍号匹配：两张表都需配置学籍号列")
        else:
            self.subtitle.setText(
                "数据表 → 信息表　|　姓名拼音 + 性别 + 生日匹配　|　导出保持信息表原格式"
            )
            self.status.setText("未启用学籍号匹配，仅按三要素匹配")

    def toggle_fullscreen(self):
        if self.isFullScreen():
            self.showMaximized()
            self.full_btn.setText("全屏显示 (F11)")
        else:
            self.showFullScreen()
            self.full_btn.setText("退出全屏 (F11)")
            self.status.setText("全屏模式：按 F11 或右上角按钮退出")

    def effective_export_format(self):
        text = self.format_combo.currentText()
        if text.startswith("跟随"):
            return "xls" if _is_xls(self.info_panel.path_edit.text().strip()) else "xlsx"
        return "xls" if text == "xls" else "xlsx"

    def on_format_changed(self):
        ext = "." + self.effective_export_format()
        for edit in (self.out_edit, self.extra_edit):
            text = edit.text().strip()
            if text:
                edit.setText(os.path.splitext(text)[0] + ext)

    def _suggest_output(self):
        return os.path.join(os.path.expanduser("~"), "Desktop", "视力数据回填结果." + self.effective_export_format())

    def _default_extra_path(self):
        out_text = self.out_edit.text().strip() or self._suggest_output()
        base, _ = os.path.splitext(out_text)
        return base + "_异常信息记录." + self.effective_export_format()

    def choose_output(self):
        fmt = self.effective_export_format()
        current = self.out_edit.text().strip() or self._suggest_output()
        path, _ = QFileDialog.getSaveFileName(
            self, "选择回填结果保存位置", current,
            "Excel 97-2003 工作簿 (*.xls)" if fmt == "xls" else "Excel 工作簿 (*.xlsx)",
        )
        if not path:
            return
        self.out_edit.setText(os.path.splitext(path)[0] + "." + fmt)
        if not self.extra_edit.text().strip():
            self.extra_edit.setText(self._default_extra_path())

    def choose_extra(self):
        fmt = self.effective_export_format()
        suggested = self.extra_edit.text().strip() or self._default_extra_path()
        path, _ = QFileDialog.getSaveFileName(
            self, "选择异常信息记录文件保存位置", suggested,
            "Excel 97-2003 工作簿 (*.xls)" if fmt == "xls" else "Excel 工作簿 (*.xlsx)",
        )
        if path:
            self.extra_edit.setText(os.path.splitext(path)[0] + "." + fmt)

    def run(self):
        for panel in (self.data_panel, self.info_panel):
            path = panel.path_edit.text().strip()
            if not path or not os.path.isfile(path):
                QMessageBox.warning(self, "缺少文件", "请先选择【%s】的 .xls / .xlsx 文件。" % panel.title())
                return
            if panel.sheet_combo.currentIndex() < 0:
                QMessageBox.warning(self, "缺少工作表", "请选择【%s】的工作表。" % panel.title())
                return
        try:
            data_map = self.data_panel.mapping()
            info_map = self.info_panel.mapping()
        except ValueError as exc:
            QMessageBox.warning(self, "映射未完成", str(exc))
            return

        out_path = self.out_edit.text().strip()
        extra_path = self.extra_edit.text().strip()
        if not out_path or not extra_path:
            QMessageBox.warning(self, "缺少保存路径", "请先选择【回填结果】和【异常信息】两个保存位置。")
            return
        export_format = self.effective_export_format()
        out_path = os.path.splitext(out_path)[0] + "." + export_format
        extra_path = os.path.splitext(extra_path)[0] + "." + export_format
        if os.path.abspath(out_path) == os.path.abspath(extra_path):
            QMessageBox.warning(self, "路径冲突", "两个输出文件不能使用同一路径。")
            return
        originals = {
            os.path.abspath(self.data_panel.path_edit.text().strip()),
            os.path.abspath(self.info_panel.path_edit.text().strip()),
        }
        if os.path.abspath(out_path) in originals or os.path.abspath(extra_path) in originals:
            QMessageBox.warning(self, "路径冲突", "输出路径不能覆盖原数据表或原信息表。")
            return

        data_header_row, data_header_rows = self.data_panel.header_settings()
        info_header_row, info_header_rows = self.info_panel.header_settings()
        data_sheets = self.data_panel.current_sheets()
        config = {
            "data_path": self.data_panel.path_edit.text().strip(),
            "data_sheet": data_sheets[0] if data_sheets else "",
            "data_sheets": data_sheets,
            "data_header_row": data_header_row,
            "data_header_rows": data_header_rows,
            "info_path": self.info_panel.path_edit.text().strip(),
            "info_sheet": self.info_panel.sheet_combo.currentText(),
            "info_header_row": info_header_row,
            "info_header_rows": info_header_rows,
            "data_map": data_map,
            "info_map": info_map,
            "output_path": out_path,
            "extra_output_path": extra_path,
            "output_format": export_format,
            "use_sid": self.use_sid_check.isChecked(),
        }

        self.run_btn.setEnabled(False)
        self.progress.setValue(0)
        self.status.setText("处理中...")
        self.thread = BackfillThread(config, self)
        self.thread.progress.connect(self.on_progress)
        self.thread.succeeded.connect(self.on_success)
        self.thread.failed.connect(self.on_failed)
        self.thread.finished.connect(self.on_thread_finished)
        self.thread.start()

    def on_progress(self, percent, message):
        self.progress.setValue(percent)
        self.status.setText(message)

    def on_success(self, stats):
        text = (
            "处理完成！\n\n"
            "数据表：%d 个工作表，共 %d 行\n"
            "信息表有效行数：%d\n"
            "成功匹配：%d 行（其中按学籍号匹配：%d 行）\n"
            "未查询到：%d 行\n"
            "信息不完整（未导入）：%d 行\n"
            "冲突行数：%d 行（涉及 %d 条数据表记录）\n"
            "异常文件共 %d 行，分三张表：\n"
            "  「异常信息记录」%d 行（冲突/过滤类）\n"
            "   数据表冲突：%d，信息表冲突：%d，双方冲突：%d，\n"
            "   同名同生日无视力数据已过滤：%d，视力数据不完整：%d\n"
            "  「信息表中未找到」%d 行（含信息缺失 %d 行）\n"
            "  「学籍号问题」%d 行（不一致 %d，同学籍号多人 %d，其中已匹配进 %d）\n"
            "OK 镜佩戴者默认填「否」：%d 行\n"
            "导出格式：%s\n\n"
            "回填结果：%s\n"
            "异常信息：%s"
        ) % (
            stats.get("data_sheets", 1), stats.get("data_rows", 0),
            stats["info_rows"], stats["matched"], stats["sid_matched"],
            stats["unmatched_info"], stats["info_incomplete"],
            stats["conflict_rows"], stats["conflict_keys"], stats["extra_rows"],
            stats["extra_data_rows"],
            stats["extra_data_conflict"], stats["extra_info_conflict"],
            stats["extra_both_conflict"], stats["extra_no_vision"],
            stats["extra_vision_incomplete"],
            stats["extra_not_found_rows"], stats["extra_no_key"],
            stats["extra_sid_rows"], stats["extra_sid_mismatch"],
            stats["extra_sid_multi"], stats["extra_sid_matched"],
            stats["ok_filled"],
            stats["output_format"].upper(),
            stats["output"], stats["extra_output"],
        )
        QMessageBox.information(self, "完成", text)
        self.status.setText("完成")

    def on_failed(self, message):
        detail = message if len(message) <= 1500 else message[:1500] + "\n...(已截断)"
        QMessageBox.critical(self, "执行失败", detail)
        self.status.setText("失败")

    def on_thread_finished(self):
        self.run_btn.setEnabled(True)


# --------------------------------------------------------------------------- #
# 自检
# --------------------------------------------------------------------------- #
def self_test():
    import tempfile
    from openpyxl import Workbook

    with tempfile.TemporaryDirectory() as temp_dir:
        def build(path, sheet, header, rows, extra_sheet=None):
            wb = Workbook()
            ws = wb.active
            ws.title = sheet
            ws.append(header)
            for row in rows:
                ws.append([row.get(name) for name in header])
            if extra_sheet:
                wb.create_sheet(extra_sheet).append(["忽略"])
            wb.save(path)

        def dvals(name, dob, gender="男", left=1.0, right=1.0, sleft=-1.0,
                  sright=-1.0, cleft=-0.5, cright=-0.5, aleft=180, aright=180,
                  sid=None, extra="附加"):
            return {
                SID_FIELD: sid, "姓名": name, "出生日期": dob, GENDER_FIELD: gender,
                "右眼裸眼视力": right, "左眼裸眼视力": left, "额外列": extra,
                "左眼球镜": sleft, "右眼球镜": sright,
                "左眼柱镜": cleft, "右眼柱镜": cright,
                "左眼轴位": aleft, "右眼轴位": aright,
            }

        def ivals(name, dob, remark, cls, gender="男", ok=None, sid=None):
            return {
                "姓名": name, "出生日期": dob, GENDER_FIELD: gender,
                "右眼裸眼视力": 0.5, "左眼裸眼视力": 0.5,
                "右眼球镜": -9.0, "左眼球镜": -9.0,
                "右眼柱镜": -9.0, "左眼柱镜": -9.0,
                "右眼轴位": 1, "左眼轴位": 1,
                "备注": remark, OK_FIELD: ok, "班级": cls, SID_FIELD: sid,
            }

        def mapping(header, fields):
            return {field: list(header).index(field) + 1 for field in fields}

        def cell(ws, row, colmap, field):
            return ws.cell(row=row, column=colmap[field]).value

        # ============ 场景 1：基础回归（学籍号均为空，走三要素，行为同 v1.1） ============
        data_path = os.path.join(temp_dir, "data.xlsx")
        info_path = os.path.join(temp_dir, "info.xlsx")
        out_path = os.path.join(temp_dir, "out.xlsx")
        extra_out_path = os.path.join(temp_dir, "out_extra.xlsx")

        data_header = [SID_FIELD, "姓名", "出生日期", "右眼裸眼视力",
                       "左眼裸眼视力", "额外列", GENDER_FIELD] + VISION_FIELDS[2:]
        info_header = ["姓名", "出生日期", "右眼裸眼视力", "左眼裸眼视力",
                       "右眼球镜", "左眼球镜", "右眼柱镜", "左眼柱镜",
                       "右眼轴位", "左眼轴位", "备注", OK_FIELD, "班级",
                       GENDER_FIELD, SID_FIELD]

        build(data_path, "数据", data_header, [
            dvals("张三", "1990/1/2"),
            dvals("张三", "1990-01-02", left=0.8, right=0.8, sleft=-2.0,
                  sright=-2.0, cleft=0, cright=0, aleft=90, aright=90),
            dvals("李四", "1991/3/4", left=1.1, right=1.2, sleft=-3.0,
                  sright=-2.5, cleft=-0.75, cright=-0.5, aleft=120, aright=110),
            dvals("王五", "1992/5/6", left=0.7, right=0.6, sleft=1.0,
                  sright=1.5, cleft=0.5, cright=0.25, aleft=45, aright=60),
            dvals("赵 六", "1993年6月7日", left=0.9, right=1.0, sleft=-1.5,
                  sright=-1.25, cleft=-0.25, cright=-0.5, aleft=30, aright=40),
            dvals("周八", "1995/8/9", left=0.9, right=0.9, sleft=-1.0,
                  sright=-1.0, cleft=0, cright=0, aleft=180, aright=180),
            dvals("吴九", to_excel(datetime(1996, 9, 10)), sleft=0, sright=0,
                  cleft=0, cright=0, aleft=90, aright=90),
        ], "无关sheet")

        build(info_path, "信息", info_header, [
            ivals("张三", "1990-01-02", "原备注1", "一班"),
            ivals("李四", "1991-03-04", "原备注2", "一班", ok="是"),
            ivals("赵六", "1993/6/7", "原备注3", "二班"),
            ivals("孙七", "1994-07-08", "原备注4", "二班", ok="是"),
            ivals("周八", "1995-08-09", "原备注5", "三班"),
            ivals("周八", "1995/8/9", "原备注6", "三班"),
            ivals("吴九", "1996/9/10", "原备注7", "三班"),
        ], "其他")

        dh = read_header(data_path, "数据")
        ih = read_header(info_path, "信息")
        imap = mapping(ih, INFO_FIELDS)
        stats = run_backfill({
            "data_path": data_path, "data_sheet": "数据",
            "info_path": info_path, "info_sheet": "信息",
            "data_map": mapping(dh, DATA_FIELDS),
            "info_map": imap,
            "output_path": out_path,
            "extra_output_path": extra_out_path,
        })
        assert stats["info_rows"] == 7, stats
        assert stats["matched"] == 3, stats
        assert stats["sid_matched"] == 0, stats
        assert stats["unmatched_info"] == 1, stats
        assert stats["conflict_rows"] == 3, stats
        assert stats["ok_filled"] == 4, stats
        assert stats["extra_rows"] == 4, stats
        assert stats["extra_unmatched"] == 1, stats
        assert stats["extra_data_conflict"] == 2, stats
        assert stats["extra_info_conflict"] == 1, stats
        assert stats["extra_sid_mismatch"] == 0, stats
        assert stats["extra_sid_multi"] == 0, stats
        assert stats["output_format"] == "xlsx", stats
        assert stats["extra_output"] == extra_out_path, stats
        assert not os.path.exists(os.path.join(temp_dir, "out_异常信息记录.xlsx"))

        wb = load_workbook(out_path, data_only=False)
        assert wb.sheetnames == ["信息"], wb.sheetnames
        ws = wb["信息"]
        for field in VISION_FIELDS:
            assert cell(ws, 2, imap, field) is None
        assert cell(ws, 2, imap, "备注") == TEXT_CONFLICT
        assert cell(ws, 3, imap, "右眼裸眼视力") == 1.2
        assert cell(ws, 3, imap, "左眼裸眼视力") == 1.1
        assert cell(ws, 3, imap, "右眼球镜") == -2.5
        assert cell(ws, 3, imap, "左眼球镜") == -3.0
        assert cell(ws, 3, imap, "备注") == "原备注2"
        assert cell(ws, 3, imap, OK_FIELD) == "否"
        assert cell(ws, 4, imap, "右眼裸眼视力") == 1.0
        assert cell(ws, 4, imap, "左眼裸眼视力") == 0.9
        assert cell(ws, 4, imap, OK_FIELD) == "否"
        assert cell(ws, 5, imap, "右眼裸眼视力") == 0.5
        assert cell(ws, 5, imap, "备注") == TEXT_NOT_FOUND
        assert cell(ws, 5, imap, OK_FIELD) == "否"
        for row_no in (6, 7):
            for field in VISION_FIELDS:
                assert cell(ws, row_no, imap, field) is None
            assert cell(ws, row_no, imap, "备注") == TEXT_CONFLICT
            assert cell(ws, row_no, imap, OK_FIELD) is None
        assert cell(ws, 8, imap, "右眼裸眼视力") == 1.0
        assert cell(ws, 8, imap, "备注") == "原备注7"
        assert cell(ws, 8, imap, OK_FIELD) == "否"
        wb.close()

        expected_extra_header = [
            REASON_COLUMN, GROUP_COLUMN, RESULT_COLUMN,
            SID_FIELD, "姓名", "出生日期", "额外列", GENDER_FIELD,
            "右眼裸眼视力", "左眼裸眼视力", "右眼球镜", "左眼球镜",
            "右眼柱镜", "左眼柱镜", "右眼轴位", "左眼轴位",
        ]
        wb_extra = load_workbook(extra_out_path, data_only=False)
        assert wb_extra.sheetnames == [
            EXTRA_SHEET_NAME, NOT_FOUND_SHEET_NAME, SID_SHEET_NAME
        ], wb_extra.sheetnames
        xmap = {name: i + 1 for i, name in enumerate(expected_extra_header)}
        # 异常信息记录表：只放冲突/过滤类（张三两条、周八一条）
        extra = wb_extra[EXTRA_SHEET_NAME]
        assert [c.value for c in extra[1]] == expected_extra_header
        assert extra.max_row == 4
        assert extra.cell(row=2, column=1).value == REASON_DATA_CONFLICT
        assert extra.cell(row=2, column=xmap["姓名"]).value == "张三"
        assert extra.cell(row=3, column=1).value == REASON_DATA_CONFLICT
        assert extra.cell(row=4, column=1).value == REASON_INFO_CONFLICT
        assert extra.cell(row=4, column=xmap["姓名"]).value == "周八"
        # 组号与处理结果：张三两条同组相邻且组号相同，均为未写入
        assert extra.cell(row=2, column=xmap[GROUP_COLUMN]).value == "G1"
        assert extra.cell(row=3, column=xmap[GROUP_COLUMN]).value == "G1"
        assert extra.cell(row=4, column=xmap[GROUP_COLUMN]).value == "G2"
        for row_no in range(2, 5):
            assert extra.cell(row=row_no, column=xmap[RESULT_COLUMN]).value == RESULT_NOT_WRITTEN
        # 信息表中未找到表：只放王五
        not_found = wb_extra[NOT_FOUND_SHEET_NAME]
        assert [c.value for c in not_found[1]] == expected_extra_header
        assert not_found.max_row == 2
        assert not_found.cell(row=2, column=1).value == REASON_NOT_FOUND
        assert not_found.cell(row=2, column=xmap["姓名"]).value == "王五"
        assert not_found.cell(row=2, column=xmap["额外列"]).value == "附加"
        assert not_found.cell(row=2, column=xmap["右眼裸眼视力"]).value == 0.6
        assert not_found.cell(row=2, column=xmap["左眼裸眼视力"]).value == 0.7
        assert not_found.cell(row=2, column=xmap[GROUP_COLUMN]).value == "G1"
        # 学籍号问题表：本场景无内容，仅有表头
        sid_sheet = wb_extra[SID_SHEET_NAME]
        assert [c.value for c in sid_sheet[1]] == expected_extra_header
        assert sid_sheet.max_row == 1
        wb_extra.close()

        # ============ 场景 1b：交错的同组异常行被排到一起 ============
        # 数据表顺序 A1, B1, A2（A1/A2 同三要素但中间夹了 B1），
        # 且信息表 A、B 各有两行 -> 全部冲突进异常；期望异常表顺序 A1,A2,B1
        grp_data = os.path.join(temp_dir, "grp_data.xlsx")
        grp_info = os.path.join(temp_dir, "grp_info.xlsx")
        grp_out = os.path.join(temp_dir, "grp_out.xlsx")
        grp_extra = os.path.join(temp_dir, "grp_extra.xlsx")
        build(grp_data, "数据", DATA_FIELDS, [
            dvals("甲甲", "2010-01-01", left=1.0, right=1.0),
            dvals("乙乙", "2011-01-01", left=1.0, right=1.0),
            dvals("甲甲", "2010-01-01", left=0.8, right=0.8),
        ])
        build(grp_info, "信息", DATA_FIELDS + ["备注", OK_FIELD], [
            ivals("甲甲", "2010-01-01", "甲备注1", "一班"),
            ivals("甲甲", "2010-01-01", "甲备注2", "一班"),
            ivals("乙乙", "2011-01-01", "乙备注1", "一班"),
            ivals("乙乙", "2011-01-01", "乙备注2", "一班"),
        ])
        run_backfill({
            "data_path": grp_data, "data_sheet": "数据",
            "info_path": grp_info, "info_sheet": "信息",
            "data_map": mapping(read_header(grp_data, "数据"), DATA_FIELDS),
            "info_map": mapping(read_header(grp_info, "信息"), INFO_FIELDS), "output_path": grp_out,
            "extra_output_path": grp_extra,
        })
        wb = load_workbook(grp_extra, data_only=False)
        sh = wb[EXTRA_SHEET_NAME]
        hmap = {c.value: i + 1 for i, c in enumerate(sh[1])}
        assert sh.max_row == 4
        names = [sh.cell(row=r, column=hmap["姓名"]).value for r in range(2, 5)]
        assert names == ["甲甲", "甲甲", "乙乙"], names
        assert [sh.cell(row=r, column=hmap["右眼裸眼视力"]).value for r in range(2, 5)] == [1.0, 0.8, 1.0]
        assert [sh.cell(row=r, column=hmap[GROUP_COLUMN]).value for r in range(2, 5)] == ["G1", "G1", "G2"]
        wb.close()

        # 信息表未配置 OK 镜列时跳过该规则
        info_map_no_ok = {k: v for k, v in imap.items() if k != OK_FIELD}
        stats_no_ok = run_backfill({
            "data_path": data_path, "data_sheet": "数据",
            "info_path": info_path, "info_sheet": "信息",
            "data_map": mapping(dh, DATA_FIELDS), "info_map": info_map_no_ok,
            "output_path": os.path.join(temp_dir, "out_no_ok.xlsx"),
        })
        assert stats_no_ok["ok_filled"] == 0, stats_no_ok
        assert stats_no_ok["matched"] == 3, stats_no_ok

        # ============ 场景 2：同名同生日无视力数据被过滤 ============
        filtered_data = os.path.join(temp_dir, "filtered_data.xlsx")
        filtered_info = os.path.join(temp_dir, "filtered_info.xlsx")
        filtered_out = os.path.join(temp_dir, "filtered_out.xlsx")
        filtered_extra = os.path.join(temp_dir, "filtered_extra.xlsx")
        std_header = DATA_FIELDS + ["备注", OK_FIELD]
        simap = mapping(std_header, INFO_FIELDS)

        def blank(name, dob):
            row = dvals(name, dob)
            for field in VISION_FIELDS:
                row[field] = None
            return row

        build(filtered_data, "数据", DATA_FIELDS, [
            dvals("郑十", "2000-01-01"),
            blank("郑十", "2000/1/1"),
            dvals("钱十一", "2001-02-02", left=1.2, right=1.2),
            dvals("钱十一", "2001/2/2", left=1.3, right=1.3),
            blank("钱十一", "2001-02-02"),
        ])
        zheng = ivals("郑十", "2000-01-01", "郑备注", "一班")
        qian = ivals("钱十一", "2001-02-02", "钱备注", "一班")
        build(filtered_info, "信息", std_header, [zheng, qian])

        stats_filtered = run_backfill({
            "data_path": filtered_data, "data_sheet": "数据",
            "info_path": filtered_info, "info_sheet": "信息",
            "data_map": mapping(read_header(filtered_data, "数据"), DATA_FIELDS),
            "info_map": simap, "output_path": filtered_out,
            "extra_output_path": filtered_extra,
        })
        assert stats_filtered["matched"] == 1, stats_filtered
        assert stats_filtered["conflict_rows"] == 1, stats_filtered
        assert stats_filtered["ok_filled"] == 1, stats_filtered
        assert stats_filtered["extra_rows"] == 4, stats_filtered
        assert stats_filtered["extra_no_vision"] == 2, stats_filtered
        assert stats_filtered["extra_data_conflict"] == 2, stats_filtered
        wb = load_workbook(filtered_out, data_only=False)
        ws = wb["信息"]
        assert cell(ws, 2, simap, "右眼裸眼视力") == 1.0
        assert cell(ws, 2, simap, "备注") == "郑备注"
        assert cell(ws, 3, simap, "备注") == TEXT_CONFLICT
        wb.close()

        # ============ 场景 2b：视力数据不完整（8 项没填满）不导入 ============
        inc_data = os.path.join(temp_dir, "inc_data.xlsx")
        inc_info = os.path.join(temp_dir, "inc_info.xlsx")
        inc_out = os.path.join(temp_dir, "inc_out.xlsx")
        inc_extra = os.path.join(temp_dir, "inc_extra.xlsx")
        build(inc_data, "数据", DATA_FIELDS, [
            dvals("赵一", "2002-01-01"),                                        # 8 项齐全
            dvals("孙二", "2002-02-02", sleft=None, sright=None,
                  cleft=None, cright=None),                                     # 仅 4 项
            dvals("周二", "2002-03-03", left=None, right=None, sleft=None,
                  sright=None, cleft=None, cright=None, aleft=None,
                  aright=None),                                                 # 0 项
            dvals("吴三", "2002-04-04", sleft=None, sright=None,
                  cleft=None, cright=None),                                     # 同组残行
            dvals("吴三", "2002-04-04"),                                        # 同组完整行
        ])
        # 模拟真实场景：信息表视力列本来就是空的（待回填）
        inc_sun = ivals("孙二", "2002-02-02", "孙备注", "一班")
        inc_zhou = ivals("周二", "2002-03-03", "周备注", "一班")
        for field in VISION_FIELDS:
            inc_sun[field] = None
            inc_zhou[field] = None
        build(inc_info, "信息", std_header, [
            ivals("赵一", "2002-01-01", "赵备注", "一班"),
            inc_sun,
            inc_zhou,
            ivals("吴三", "2002-04-04", "吴备注", "一班"),
        ])
        stats_inc = run_backfill({
            "data_path": inc_data, "data_sheet": "数据",
            "info_path": inc_info, "info_sheet": "信息",
            "data_map": mapping(read_header(inc_data, "数据"), DATA_FIELDS),
            "info_map": simap, "output_path": inc_out,
            "extra_output_path": inc_extra,
        })
        assert stats_inc["matched"] == 2, stats_inc
        assert stats_inc["info_incomplete"] == 2, stats_inc
        assert stats_inc["unmatched_info"] == 0, stats_inc
        assert stats_inc["extra_vision_incomplete"] == 3, stats_inc
        assert stats_inc["extra_no_vision"] == 0, stats_inc
        assert stats_inc["extra_rows"] == 3, stats_inc
        assert stats_inc["ok_filled"] == 2, stats_inc
        wb = load_workbook(inc_out, data_only=False)
        ws = wb["信息"]
        # 完整行正常写入；不完整行保持原值，备注标注「信息不完整」
        assert cell(ws, 2, simap, "备注") == "赵备注"
        assert cell(ws, 2, simap, "右眼裸眼视力") == 1.0
        assert cell(ws, 3, simap, "备注") == TEXT_INCOMPLETE
        assert cell(ws, 3, simap, "右眼裸眼视力") is None
        assert cell(ws, 4, simap, "备注") == TEXT_INCOMPLETE
        assert cell(ws, 4, simap, "右眼裸眼视力") is None
        # 同组一条完整一条残缺：完整的那条写入，信息表备注不改
        assert cell(ws, 5, simap, "备注") == "吴备注"
        assert cell(ws, 5, simap, "右眼裸眼视力") == 1.0
        wb.close()
        wb = load_workbook(inc_extra, data_only=False)
        assert wb.sheetnames == [EXTRA_SHEET_NAME, NOT_FOUND_SHEET_NAME,
                                SID_SHEET_NAME], wb.sheetnames
        inc_sheet = wb[EXTRA_SHEET_NAME]
        inc_head = [c.value for c in inc_sheet[1]]
        inc_xmap = {name: i + 1 for i, name in enumerate(inc_head)}
        assert inc_sheet.max_row == 4, inc_sheet.max_row
        reasons = [inc_sheet.cell(row=r, column=1).value for r in range(2, 5)]
        for text in reasons:
            assert text.startswith(REASON_VISION_INCOMPLETE), text
        assert "仅 4 项有值" in reasons[0] or "仅 4 项有值" in reasons[1]
        assert "均无数据" in "".join(reasons)
        # 同组完整数据已写入时追加说明
        assert any(text.endswith(REASON_VISION_INCOMPLETE_IMPORTED) for text in reasons)
        for r in range(2, 5):
            assert inc_sheet.cell(row=r, column=inc_xmap[RESULT_COLUMN]).value == RESULT_NOT_WRITTEN
        assert wb[NOT_FOUND_SHEET_NAME].max_row == 1, wb[NOT_FOUND_SHEET_NAME].max_row
        assert wb[SID_SHEET_NAME].max_row == 1, wb[SID_SHEET_NAME].max_row
        wb.close()

        # ============ 场景 3：性别校验 ============
        gender_data = os.path.join(temp_dir, "gender_data.xlsx")
        gender_info = os.path.join(temp_dir, "gender_info.xlsx")
        gender_out = os.path.join(temp_dir, "gender_out.xlsx")
        gender_extra = os.path.join(temp_dir, "gender_extra.xlsx")
        build(gender_data, "数据", DATA_FIELDS, [
            dvals("王小明", "2005-01-02", gender="男"),
            dvals("王小明", "2005-01-02", gender="女", left=0.8, right=0.8),
            dvals("刘洋", "2006-03-04", gender="m", left=1.2, right=1.2),
            dvals("陈晨", "2007-05-06", gender=None, left=1.1, right=1.1),
        ])
        build(gender_info, "信息", std_header, [
            ivals("王小明", "2005-01-02", "备注男", "一班", gender="男"),
            ivals("王小明", "2005-01-02", "备注女", "一班", gender="女"),
            ivals("刘洋", "2006-03-04", "备注刘", "一班", gender="男性"),
            ivals("陈晨", "2007-05-06", "备注陈", "一班", gender="男"),
        ])
        stats_gender = run_backfill({
            "data_path": gender_data, "data_sheet": "数据",
            "info_path": gender_info, "info_sheet": "信息",
            "data_map": mapping(read_header(gender_data, "数据"), DATA_FIELDS),
            "info_map": simap, "output_path": gender_out,
            "extra_output_path": gender_extra,
        })
        assert stats_gender["matched"] == 3, stats_gender
        assert stats_gender["conflict_rows"] == 0, stats_gender
        assert stats_gender["unmatched_info"] == 1, stats_gender
        assert stats_gender["extra_rows"] == 1, stats_gender
        assert stats_gender["extra_no_key"] == 1, stats_gender
        wb = load_workbook(gender_out, data_only=False)
        ws = wb["信息"]
        assert cell(ws, 2, simap, "右眼裸眼视力") == 1.0
        assert cell(ws, 3, simap, "右眼裸眼视力") == 0.8
        assert cell(ws, 4, simap, "右眼裸眼视力") == 1.2
        assert cell(ws, 5, simap, "备注") == TEXT_NOT_FOUND
        wb.close()
        assert gender_key("男") == gender_key("M") == gender_key("1") == "M"
        assert gender_key("女") == gender_key("F") == gender_key("2") == "F"
        # 数值单元格（.xls 常读成浮点）与文本 "1.0" 也要能归一化
        assert gender_key(1) == gender_key(1.0) == gender_key("1.0") == "M"
        assert gender_key(2) == gender_key(2.0) == gender_key("2.0") == "F"
        assert make_key("张三", "2000-01-01", "男") == make_key("张三", "2000-01-01", 1.0)
        assert make_key("张三", "2000-01-01", "女") == make_key("张三", "2000-01-01", 2.0)
        assert make_key("张三", "2000-01-01", "男") != make_key("张三", "2000-01-01", 2.0)

        # ============ 场景 3b：同键一空一有效，信息表只有一行（回归 bug） ============
        # 有学籍号无视力数据的行被过滤后，不能再作为数据源触发「信息表多行」冲突
        bug_data = os.path.join(temp_dir, "bug_data.xlsx")
        bug_info = os.path.join(temp_dir, "bug_info.xlsx")
        bug_out = os.path.join(temp_dir, "bug_out.xlsx")
        bug_extra = os.path.join(temp_dir, "bug_extra.xlsx")
        empty_row = dvals("张三", "2000-01-01", sid="S1")
        for field in VISION_FIELDS:
            empty_row[field] = None
        build(bug_data, "数据", DATA_FIELDS, [
            empty_row,
            dvals("张三", "2000-01-01", left=1.0, right=1.0),
        ])
        build(bug_info, "信息", std_header, [
            ivals("张三", "2000-01-01", "原备注1", "一班", sid="S1"),
        ])
        stats_bug = run_backfill({
            "data_path": bug_data, "data_sheet": "数据",
            "info_path": bug_info, "info_sheet": "信息",
            "data_map": mapping(read_header(bug_data, "数据"), DATA_FIELDS),
            "info_map": simap, "output_path": bug_out,
            "extra_output_path": bug_extra,
        })
        assert stats_bug["matched"] == 1, stats_bug
        assert stats_bug["conflict_rows"] == 0, stats_bug
        assert stats_bug["extra_rows"] == 1, stats_bug
        assert stats_bug["extra_no_vision"] == 1, stats_bug
        wb = load_workbook(bug_out, data_only=False)
        ws = wb["信息"]
        assert cell(ws, 2, simap, "右眼裸眼视力") == 1.0
        assert cell(ws, 2, simap, "备注") == "原备注1"
        wb.close()
        wb = load_workbook(bug_extra, data_only=False)
        assert wb[EXTRA_SHEET_NAME].cell(row=2, column=1).value == (
            REASON_NO_VISION + REASON_NO_VISION_IMPORTED
        )
        assert "有视力数据一条已记录" in wb[EXTRA_SHEET_NAME].cell(row=2, column=1).value
        wb.close()

        # 场景 3d：数据表带 OK 镜列时，异常表把它排到最后一列
        ok_data = os.path.join(temp_dir, "ok_data.xlsx")
        ok_info = os.path.join(temp_dir, "ok_info.xlsx")
        ok_out = os.path.join(temp_dir, "ok_out.xlsx")
        ok_extra = os.path.join(temp_dir, "ok_extra.xlsx")
        ok_empty = dvals("张三", "2000-01-01", sid="S1")
        for field in VISION_FIELDS:
            ok_empty[field] = None
        ok_empty[OK_FIELD] = "否"
        ok_full = dvals("张三", "2000-01-01", left=1.0, right=1.0)
        ok_full[OK_FIELD] = "否"
        build(ok_data, "数据", DATA_FIELDS + [OK_FIELD], [ok_empty, ok_full])
        build(ok_info, "信息", std_header, [
            ivals("张三", "2000-01-01", "原备注1", "一班", sid="S1"),
        ])
        run_backfill({
            "data_path": ok_data, "data_sheet": "数据",
            "info_path": ok_info, "info_sheet": "信息",
            "data_map": mapping(read_header(ok_data, "数据"), DATA_FIELDS),
            "info_map": simap, "output_path": ok_out,
            "extra_output_path": ok_extra,
        })
        wb = load_workbook(ok_extra, data_only=False)
        header = [c.value for c in wb[EXTRA_SHEET_NAME][1]]
        assert header[-1] == OK_FIELD, header
        wb.close()

        # 场景 3c：同组有效数据未导入 -> 过滤行不带"已导入"说明
        noimp_data = os.path.join(temp_dir, "noimp_data.xlsx")
        noimp_info = os.path.join(temp_dir, "noimp_info.xlsx")
        noimp_out = os.path.join(temp_dir, "noimp_out.xlsx")
        noimp_extra = os.path.join(temp_dir, "noimp_extra.xlsx")
        noimp_empty = dvals("张三", "2000-01-01")
        for field in VISION_FIELDS:
            noimp_empty[field] = None
        build(noimp_data, "数据", DATA_FIELDS, [
            noimp_empty, dvals("张三", "2000-01-01", left=1.0, right=1.0),
        ])
        build(noimp_info, "信息", std_header, [
            ivals("李四", "2000-01-01", "无关行", "一班", sid="X"),
        ])
        stats_noimp = run_backfill({
            "data_path": noimp_data, "data_sheet": "数据",
            "info_path": noimp_info, "info_sheet": "信息",
            "data_map": mapping(read_header(noimp_data, "数据"), DATA_FIELDS),
            "info_map": simap, "output_path": noimp_out,
            "extra_output_path": noimp_extra,
        })
        assert stats_noimp["matched"] == 0, stats_noimp
        wb = load_workbook(noimp_extra, data_only=False)
        sh = wb[EXTRA_SHEET_NAME]
        assert sh.cell(row=2, column=1).value == REASON_NO_VISION
        assert REASON_NO_VISION_IMPORTED not in str(sh.cell(row=2, column=1).value)
        wb.close()

        # ============ 场景 4：学籍号校验全部分支 ============
        sid_data = os.path.join(temp_dir, "sid_data.xlsx")
        sid_info = os.path.join(temp_dir, "sid_info.xlsx")
        sid_out = os.path.join(temp_dir, "sid_out.xlsx")
        sid_extra = os.path.join(temp_dir, "sid_extra.xlsx")
        build(sid_data, "数据", DATA_FIELDS, [
            dvals("张三", "2000-01-01", sid="1001"),
            dvals("李四", "2001-02-03", sid="2001", left=1.2, right=1.2),
            dvals("王五", "2002-03-04", sid="4001", left=1.3, right=1.3),
            dvals("周九", "2003-04-05", gender="男", sid="5001"),
            dvals("周九", "2003-04-05", gender="女", sid="5001", left=0.9, right=0.9),
            dvals("钱七", "2004-05-06", sid="", left=1.1, right=1.1),
            dvals("孙八", "2005-06-07", sid="6001", left=1.4, right=1.4),
        ])
        build(sid_info, "信息", std_header, [
            ivals("张三", "2000-01-01", "备注A", "一班", sid="1001"),
            ivals("李四", "2001-02-04", "备注B1", "一班", sid="2001"),
            ivals("李四", "2001-02-03", "备注B2", "一班", sid="3001"),
            ivals("赵六", "2002-03-04", "备注C", "一班", sid="4001"),
            ivals("周九", "2003-04-05", "备注D", "一班", sid="5001"),
            ivals("钱七", "2004-05-06", "备注E", "一班", sid="8888"),
            ivals("孙八", "2005-06-07", "备注F", "一班", sid="7777"),
        ])
        stats_sid = run_backfill({
            "data_path": sid_data, "data_sheet": "数据",
            "info_path": sid_info, "info_sheet": "信息",
            "data_map": mapping(read_header(sid_data, "数据"), DATA_FIELDS),
            "info_map": simap, "output_path": sid_out,
            "extra_output_path": sid_extra,
        })
        assert stats_sid["matched"] == 5, stats_sid
        assert stats_sid["sid_matched"] == 1, stats_sid
        assert stats_sid["unmatched_info"] == 2, stats_sid
        assert stats_sid["extra_rows"] == 4, stats_sid
        assert stats_sid["extra_sid_mismatch"] == 2, stats_sid
        assert stats_sid["extra_sid_multi"] == 2, stats_sid
        assert stats_sid["extra_sid_matched"] == 2, stats_sid
        wb = load_workbook(sid_out, data_only=False)
        ws = wb["信息"]
        assert cell(ws, 2, simap, "右眼裸眼视力") == 1.0
        assert cell(ws, 3, simap, "备注") == TEXT_NOT_FOUND
        assert cell(ws, 4, simap, "右眼裸眼视力") == 1.2
        assert cell(ws, 4, simap, "备注") == "备注B2"
        assert cell(ws, 5, simap, "备注") == TEXT_NOT_FOUND
        assert cell(ws, 6, simap, "右眼裸眼视力") == 1.0
        assert cell(ws, 7, simap, "右眼裸眼视力") == 1.1
        assert cell(ws, 8, simap, "右眼裸眼视力") == 1.4
        wb.close()
        wb = load_workbook(sid_extra, data_only=False)
        sh = wb[SID_SHEET_NAME]
        s_head = [c.value for c in sh[1]]
        g_col = s_head.index(GROUP_COLUMN) + 1
        r_col = s_head.index(RESULT_COLUMN) + 1
        assert sh.cell(row=2, column=1).value == REASON_SID_MATCHED + "出生日期不一致"
        assert sh.cell(row=3, column=1).value == "学籍号与系统内不一致：姓名拼音不一致"
        assert sh.cell(row=4, column=1).value == (
            REASON_SID_MATCHED + "同学籍号对应多人：数据表 2 种/信息表 1 种"
        )
        assert sh.cell(row=5, column=1).value == "同学籍号对应多人：数据表 2 种/信息表 1 种"
        # 处理结果：李四、周九男已写入；王五、周九女未写入。周九两条同组相邻
        assert sh.cell(row=2, column=r_col).value == RESULT_WRITTEN
        assert sh.cell(row=3, column=r_col).value == RESULT_NOT_WRITTEN
        assert sh.cell(row=4, column=r_col).value == RESULT_WRITTEN
        assert sh.cell(row=5, column=r_col).value == RESULT_NOT_WRITTEN
        # 周九两条性别不同 -> 三要素分组键不同 -> 不同组（分组键是三要素，非学籍号）
        assert sh.cell(row=4, column=g_col).value != sh.cell(row=5, column=g_col).value
        # 本场景的异常全部属于学籍号问题，另外两张表应只有表头
        assert wb[EXTRA_SHEET_NAME].max_row == 1, wb[EXTRA_SHEET_NAME].max_row
        assert wb[NOT_FOUND_SHEET_NAME].max_row == 1, wb[NOT_FOUND_SHEET_NAME].max_row
        wb.close()

        # ============ 场景 4b：关闭学籍号匹配（use_sid=False） ============
        # 学籍号故意写错，但三要素能匹配 -> 应按三要素写入，且不产生任何学籍号异常
        nosid_out = os.path.join(temp_dir, "nosid_out.xlsx")
        nosid_extra = os.path.join(temp_dir, "nosid_extra.xlsx")
        nosid_data = os.path.join(temp_dir, "nosid_data.xlsx")
        nosid_info = os.path.join(temp_dir, "nosid_info.xlsx")
        build(nosid_data, "数据", DATA_FIELDS, [
            dvals("张三", "2000-01-01", sid="WRONG", left=1.0, right=1.0),
        ])
        build(nosid_info, "信息", std_header, [
            ivals("张三", "2000-01-01", "原备注1", "一班", sid="RIGHT"),
        ])
        stats_nosid = run_backfill({
            "data_path": nosid_data, "data_sheet": "数据",
            "info_path": nosid_info, "info_sheet": "信息",
            "data_map": mapping(read_header(nosid_data, "数据"), DATA_FIELDS),
            "info_map": simap, "output_path": nosid_out,
            "extra_output_path": nosid_extra, "use_sid": False,
        })
        assert stats_nosid["matched"] == 1, stats_nosid
        assert stats_nosid["sid_matched"] == 0, stats_nosid
        assert stats_nosid["extra_sid_rows"] == 0, stats_nosid
        assert stats_nosid["extra_rows"] == 0, stats_nosid
        wb = load_workbook(nosid_out, data_only=False)
        ws = wb["信息"]
        assert cell(ws, 2, simap, "右眼裸眼视力") == 1.0
        assert cell(ws, 2, simap, "备注") == "原备注1"
        wb.close()
        wb = load_workbook(nosid_extra, data_only=False)
        for name in (EXTRA_SHEET_NAME, NOT_FOUND_SHEET_NAME, SID_SHEET_NAME):
            assert wb[name].max_row == 1, (name, wb[name].max_row)
        wb.close()

        # ============ 场景 5：模糊列名自动匹配 ============
        messy_columns = [
            (1, SID_FIELD), (2, "学生姓名"), (3, "出生年月日"), (4, "右眼裸眼视力 "),
            (5, "左裸眼视力"), (6, "右眼球镜"), (7, "左眼球镜"),
            (8, "右眼柱镜"), (9, "左眼柱镜"), (10, "右眼轴位"),
            (11, "左眼轴位"), (12, "备注"), (13, "班级"), (14, GENDER_FIELD),
        ]
        expected_guess = {
            SID_FIELD: 1, "姓名": 2, "出生日期": 3, GENDER_FIELD: 14,
            "左眼裸眼视力": 5, "右眼裸眼视力": 4,
            "左眼球镜": 7, "右眼球镜": 6,
            "左眼柱镜": 9, "右眼柱镜": 8,
            "左眼轴位": 11, "右眼轴位": 10, "备注": 12,
        }
        assert auto_map_fields(INFO_FIELDS, messy_columns) == expected_guess

        # ============ 场景 6：xls 读写与格式保留 ============
        xlwt = None
        try:
            xlwt = __import__("xlwt")
        except Exception:
            pass
        if xlwt is not None:
            xls_data = os.path.join(temp_dir, "data.xls")
            xls_info = os.path.join(temp_dir, "info.xls")
            out_xls = os.path.join(temp_dir, "out_from_xls.xls")
            out_override = os.path.join(temp_dir, "out_override.xls")
            out_override_extra = os.path.join(temp_dir, "out_override_extra.xls")
            data_header, data_rows = read_table(data_path, "数据")
            info_header_check, info_rows = read_table(info_path, "信息")
            bold_col = mapping(info_header_check, INFO_FIELDS)["右眼裸眼视力"] - 1
            for path, sheet_name, header, rows in (
                (xls_data, "数据", data_header, data_rows),
                (xls_info, "信息", info_header_check, info_rows),
            ):
                book = xlwt.Workbook()
                sheet = book.add_sheet(sheet_name)
                for row_index, row in enumerate([header] + rows):
                    for col_index, value in enumerate(row):
                        if value is None:
                            continue
                        if isinstance(value, (datetime, date)):
                            value = value.strftime("%Y-%m-%d")
                        if path == xls_info and row_index == 1 and col_index == bold_col:
                            sheet.write(row_index, col_index, value, xlwt.easyxf('font: bold on'))
                        else:
                            sheet.write(row_index, col_index, value)
                book.add_sheet("无关sheet").write(0, 0, "忽略")
                book.save(path)
            assert "数据" in sheet_names(xls_data)
            stats_xls = run_backfill({
                "data_path": xls_data, "data_sheet": "数据",
                "info_path": xls_info, "info_sheet": "信息",
                "data_map": mapping(data_header, DATA_FIELDS),
                "info_map": mapping(info_header_check, INFO_FIELDS),
                "output_path": out_xls,
            })
            assert stats_xls["output_format"] == "xls", stats_xls
            assert stats_xls["matched"] == 3, stats_xls
            assert stats_xls["extra_rows"] == 4, stats_xls
            assert stats_xls["extra_data_conflict"] == 2, stats_xls
            assert stats_xls["ok_filled"] == 4, stats_xls
            expected_xls_extra = os.path.join(temp_dir, "out_from_xls_异常信息记录.xls")
            assert stats_xls["extra_output"] == expected_xls_extra, stats_xls
            rd = _get_xlrd().open_workbook(out_xls, formatting_info=True)
            assert rd.sheet_names() == ["信息"], rd.sheet_names()
            s = rd.sheet_by_name("信息")
            assert s.cell(2, 2).value == 1.2
            assert s.cell(2, 3).value == 1.1
            assert s.cell(2, 10).value == "原备注2"
            assert s.cell(2, 11).value == OK_DEFAULT
            assert s.cell(1, 10).value == TEXT_CONFLICT
            assert s.cell(4, 10).value == TEXT_NOT_FOUND
            xf = rd.xf_list[s.cell(1, 2).xf_index]
            assert rd.font_list[xf.font_index].bold, "xls 单元格样式未保留"
            rd.release_resources()
            rd_extra = _get_xlrd().open_workbook(expected_xls_extra)
            assert rd_extra.sheet_names() == [
                EXTRA_SHEET_NAME, NOT_FOUND_SHEET_NAME, SID_SHEET_NAME
            ], rd_extra.sheet_names()
            sh = rd_extra.sheet_by_name(EXTRA_SHEET_NAME)
            assert sh.cell(0, 0).value == REASON_COLUMN
            name_col = [c.value for c in sh.row(0)].index("姓名")
            assert sh.cell(1, 0).value == REASON_DATA_CONFLICT
            assert sh.cell(1, name_col).value == "张三"
            nf = rd_extra.sheet_by_name(NOT_FOUND_SHEET_NAME)
            assert nf.cell(1, 0).value == REASON_NOT_FOUND
            assert nf.cell(1, [c.value for c in nf.row(0)].index("姓名")).value == "王五"
            rd_extra.release_resources()

            stats_override = run_backfill({
                "data_path": data_path, "data_sheet": "数据",
                "info_path": info_path, "info_sheet": "信息",
                "data_map": mapping(data_header, DATA_FIELDS),
                "info_map": mapping(info_header_check, INFO_FIELDS),
                "output_path": out_override,
                "extra_output_path": out_override_extra,
                "output_format": "xls",
            })
            assert stats_override["output_format"] == "xls", stats_override
            assert stats_override["extra_output"] == out_override_extra
            rd2 = _get_xlrd().open_workbook(out_override)
            assert rd2.sheet_names() == ["信息"], rd2.sheet_names()
            rd2.release_resources()
            rd3 = _get_xlrd().open_workbook(out_override_extra)
            assert rd3.sheet_names() == [
                EXTRA_SHEET_NAME, NOT_FOUND_SHEET_NAME, SID_SHEET_NAME
            ], rd3.sheet_names()
            assert rd3.sheet_by_index(0).cell(0, 0).value == REASON_COLUMN
            rd3.release_resources()

        # ============ 场景 7：模板类文件（标题行 + 双行表头 + 批量工作表 + 无备注列） ============
        nat_data = os.path.join(temp_dir, "nat_data.xlsx")
        nat_info = os.path.join(temp_dir, "nat_info.xlsx")
        nat_out = os.path.join(temp_dir, "nat_out.xlsx")
        nat_extra = os.path.join(temp_dir, "nat_extra.xlsx")

        nat_group = ["学校名称", "姓名", "性别", "出生日期",
                     "裸眼视力", None, "球镜", None, "柱镜", None, "轴位", None]
        nat_sub = [None, None, None, None, "右眼", "左眼", "右眼", "左眼",
                   "右眼", "左眼", "右眼", "左眼"]

        def build_nat(path, sheets):
            wb = Workbook()
            wb.remove(wb.active)
            for sheet_name, rows in sheets:
                ws = wb.create_sheet(sheet_name)
                ws.cell(row=1, column=1, value="某校 2026 年视力检测数据")
                ws.merge_cells(start_row=1, start_column=1, end_row=1,
                               end_column=len(nat_group))
                for col, value in enumerate(nat_group, start=1):
                    if value:
                        ws.cell(row=2, column=col, value=value)
                for col, value in enumerate(nat_sub, start=1):
                    if value:
                        ws.cell(row=3, column=col, value=value)
                for start in (5, 7, 9, 11):
                    ws.merge_cells(start_row=2, start_column=start,
                                   end_row=2, end_column=start + 1)
                for offset, row in enumerate(rows):
                    for col, value in enumerate(row, start=1):
                        ws.cell(row=4 + offset, column=col, value=value)
            wb.save(path)
            wb.close()

        build_nat(nat_data, [
            ("初一", [
                ["一中", "张三", "男", "2013-03-05", 1.0, 1.0, -1.0, -0.75, -0.5, -0.5, 180, 175],
                ["一中", "李四", "女", "2013-07-18", 0.8, 0.9, -2.0, -1.75, None, None, None, None],
            ]),
            ("初二", [
                ["一中", "王五", "男", "2012-05-10", 1.2, 1.2, -0.5, -0.5, 0, 0, 180, 180],
            ]),
        ])

        nat_info_header = ["学校", "姓名", "性别", "出生日期",
                           "右眼裸眼视力", "左眼裸眼视力", "右眼球镜", "左眼球镜",
                           "右眼柱镜", "左眼柱镜", "右眼轴位", "左眼轴位", OK_FIELD]
        wb = Workbook()
        ws = wb.active
        ws.title = "台账"
        ws.cell(row=1, column=1, value="学生视力台账")
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(nat_info_header))
        for col, value in enumerate(nat_info_header, start=1):
            ws.cell(row=2, column=col, value=value)
        for row_no, (name, gender, dob) in enumerate(
                [("张三", "男", "2013-03-05"), ("李四", "女", "2013-07-18"),
                 ("王五", "男", "2012-05-10")], start=3):
            ws.cell(row=row_no, column=2, value=name)
            ws.cell(row=row_no, column=3, value=gender)
            ws.cell(row=row_no, column=4, value=dob)
        wb.save(nat_info)
        wb.close()

        # 表头自动识别：第 2 行起、共两行；信息表为单行表头
        assert detect_header_row(nat_data, "初一") == (2, 2), detect_header_row(nat_data, "初一")
        assert detect_header_row(nat_info, "台账") == (2, 1), detect_header_row(nat_info, "台账")
        nat_header = read_header(nat_data, "初一", 0, 0)
        assert nat_header[4] == "裸眼视力右眼", nat_header
        assert nat_header[5] == "裸眼视力左眼", nat_header
        nat_dmap = auto_map_fields(
            DATA_FIELDS, [(i + 1, "" if x is None else str(x)) for i, x in enumerate(nat_header)])
        assert SID_FIELD not in nat_dmap, nat_dmap
        assert len(nat_dmap) == len(DATA_FIELDS) - 1, nat_dmap
        nat_imap = auto_map_fields(
            INFO_FIELDS, [(i + 1, "" if x is None else str(x))
                          for i, x in enumerate(read_header(nat_info, "台账", 0, 0))])
        assert "备注" not in nat_imap, nat_imap

        stats_nat = run_backfill({
            "data_path": nat_data, "data_sheet": "初一", "data_sheets": [ALL_SHEETS],
            "data_header_row": 0, "data_header_rows": 0,
            "info_path": nat_info, "info_sheet": "台账",
            "info_header_row": 0, "info_header_rows": 0,
            "data_map": nat_dmap, "info_map": nat_imap,
            "output_path": nat_out, "extra_output_path": nat_extra,
            "use_sid": False,
        })
        assert stats_nat["data_sheets"] == 2, stats_nat
        assert stats_nat["data_rows"] == 3, stats_nat
        assert stats_nat["matched"] == 2, stats_nat
        assert stats_nat["info_incomplete"] == 1, stats_nat
        assert stats_nat["extra_rows"] == 1, stats_nat

        wb = load_workbook(nat_out, data_only=False)
        ws = wb["台账"]
        assert ws.cell(row=1, column=1).value == "学生视力台账"      # 标题行保留
        assert ws.cell(row=2, column=5).value == "右眼裸眼视力"       # 表头行保留
        assert ws.cell(row=3, column=5).value == 1.0
        assert ws.cell(row=3, column=13).value == OK_DEFAULT
        assert ws.cell(row=4, column=5).value is None                # 残缺行不写入
        wb.close()

        wb = load_workbook(nat_extra, data_only=False)
        sh = wb[EXTRA_SHEET_NAME]
        head = [c.value for c in sh[1]]
        assert SOURCE_COLUMN in head, head
        assert sh.cell(row=2, column=head.index(SOURCE_COLUMN) + 1).value == "初一"
        assert str(sh.cell(row=2, column=1).value).startswith(REASON_VISION_INCOMPLETE)
        wb.close()

        # ============ 场景 8：批量时各工作表表头不一致应报错 ============
        bad_data = os.path.join(temp_dir, "bad_data.xlsx")
        build_nat(bad_data, [
            ("初一", [["一中", "张三", "男", "2013-03-05", 1.0, 1.0,
                       -1.0, -0.75, -0.5, -0.5, 180, 175]]),
            ("初二", [["一中", "王五", "男", "2012-05-10", 1.2, 1.2,
                       -0.5, -0.5, 0, 0, 180, 180]]),
        ])
        wb = load_workbook(bad_data)
        wb["初二"].cell(row=3, column=5, value="左眼")   # 篡改第二级表头
        wb.save(bad_data)
        wb.close()
        try:
            run_backfill({
                "data_path": bad_data, "data_sheet": "初一", "data_sheets": [ALL_SHEETS],
                "data_header_row": 0, "data_header_rows": 0,
                "info_path": nat_info, "info_sheet": "台账",
                "info_header_row": 0, "info_header_rows": 0,
                "data_map": nat_dmap, "info_map": nat_imap,
                "output_path": os.path.join(temp_dir, "bad_out.xlsx"),
                "use_sid": False,
            })
            raise AssertionError("各工作表表头不一致时应当报错")
        except ValueError as exc:
            assert "表头" in str(exc), exc

        # ============ 场景 9：文件内部 dimension 不准时仍要读到数据 ============
        # 系统导出的表格常把 <dimension ref="A1"/> 写错，read_only 模式会据此读成 0 行
        import shutil as _shutil
        import zipfile as _zipfile

        dim_bad = os.path.join(temp_dir, "dim_bad.xlsx")
        _shutil.copy2(nat_data, dim_bad)
        src_zip = _zipfile.ZipFile(nat_data)
        entries = [(item, src_zip.read(item.filename)) for item in src_zip.infolist()]
        src_zip.close()
        patched = 0
        out_zip = _zipfile.ZipFile(dim_bad, "w", _zipfile.ZIP_DEFLATED)
        for item, data in entries:
            if item.filename.startswith("xl/worksheets/sheet"):
                text = data.decode("utf-8")
                new_text = re.sub(r'<dimension ref="[^"]*"/>', '<dimension ref="A1"/>', text)
                if new_text != text:
                    patched += 1
                data = new_text.encode("utf-8")
            out_zip.writestr(item, data)
        out_zip.close()
        assert patched > 0, "未能篡改 dimension，场景无效"
        dim_header, dim_rows = read_table(dim_bad, "初一", 0, 0)
        assert len(dim_rows) == 2, len(dim_rows)
        assert len(read_info_rows(dim_bad, "初一", 0, 0)) == 2
        assert dim_header[1] == "姓名", dim_header
    return True


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        self_test()
        print("SELFTEST OK")
        sys.exit(0)
    app = QApplication(sys.argv)
    icon = app_icon()
    if not icon.isNull():
        app.setWindowIcon(icon)
    window = MainWindow()
    window.showFullScreen()
    sys.exit(app.exec())
