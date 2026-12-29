# -*- coding: utf-8 -*-
"""文本/日期/DOI 规范化与通用工具。"""
from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime

# ---------------------------------------------------------------- 常量

MONTHS = {
    "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
    "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12,
}

# 我校名称别名（英文缩写/全称、中文全称）；容忍导出文本中的逗号/点号粘连
CAUC_PATTERNS = [
    r"中国民航大学",
    r"civil[\s,、]*aviation[\s,]*university[\s,]*of[\s,]*china",
    r"civil[\s,、]*aviat\w*[\s,]*univ\w*[\s,]*of[\s,]*china",
    r"civil[\s,、]*aviat\w*[\s,]*univ\w*[\s,]*china",
    r"civil[\s,、]*aviat\w*[\s,]*univ\w*",
    r"\bcauc\b",
]
_CAUC_RE = re.compile("|".join(f"(?:{p})" for p in CAUC_PATTERNS), re.IGNORECASE)

_PUNCT_RE = re.compile(r"[^\w一-鿿]+", re.UNICODE)
_WS_RE = re.compile(r"\s+")


# ---------------------------------------------------------------- 文本

def norm_text(s: object) -> str:
    """去空白、全角转半角；NaN/None 归一为空串。"""
    if s is None:
        return ""
    if isinstance(s, float) and s != s:  # NaN
        return ""
    t = str(s)
    if t.strip().lower() in ("nan", "none", "<na>", "nat", "-"):
        return ""
    t = unicodedata.normalize("NFKC", t)
    return _WS_RE.sub(" ", t).strip()


def norm_title(s: object) -> str:
    """题名规范化：小写、去标点、去空白，用于去重与模糊匹配。"""
    t = norm_text(s).lower()
    t = t.replace("&", " and ")
    t = _PUNCT_RE.sub(" ", t)
    return _WS_RE.sub(" ", t).strip()


def norm_journal(s: object) -> str:
    """刊名规范化：小写、去标点/括号注记、统一 and/&。"""
    t = norm_text(s).lower()
    t = re.sub(r"\(.*?\)", " ", t)          # 去括号注记
    t = t.replace("&", " and ")
    t = _PUNCT_RE.sub(" ", t)
    t = re.sub(r"\bthe\b", " ", t)
    return _WS_RE.sub(" ", t).strip()


def norm_doi(s: object) -> str:
    """DOI 规范化：去 URL 前缀、去尾部标点、小写。"""
    t = norm_text(s).lower()
    t = re.sub(r"^https?://(dx\.)?doi\.org/", "", t)
    t = re.sub(r"^doi:\s*", "", t)
    t = t.strip().rstrip(".;, ")
    return t


def norm_issn(s: object) -> str:
    """ISSN 规范化：仅保留数字与 X，10 位格式 XXXX-XXXX。"""
    t = re.sub(r"[^0-9xX]", "", norm_text(s))
    if len(t) == 8:
        return f"{t[:4]}-{t[4:]}".upper()
    return t.upper()


def norm_name_key(s: object) -> str:
    """人名键：去空格/点/中点、小写。"""
    t = norm_text(s).lower()
    t = re.sub(r"[.\-·•\s]+", "", t)
    return t


def is_cauc_affil(text: object) -> bool:
    """判断单位文本是否含我校（中国民航大学 / CAUC）。"""
    return bool(_CAUC_RE.search(norm_text(text)))


def split_semicolon(s: object) -> list[str]:
    parts = re.split(r"[;；]", norm_text(s))
    return [p.strip() for p in parts if p.strip()]


# ---------------------------------------------------------------- 日期

def parse_date_any(raw: object, year_hint: object = None):
    """解析多形态日期，返回 (date|None, 精度, 规范化字符串)。

    精度: day / month / year / none
    规范化字符串: YYYY-MM-DD / YYYY-MM / YYYY / ''
    """
    t = norm_text(raw)
    if not t or t.lower() in ("nan", "none", "-"):
        t = ""
    y_hint = None
    if year_hint is not None:
        m = re.search(r"(19|20)\d{2}", str(year_hint))
        if m:
            y_hint = int(m.group(0))

    if not t:
        return None, "none", ""

    # 1) ISO: 2026-08-01 00:00:00 / 2026-08-01 / 2026-08 / 2026.08.01
    m = re.match(r"((?:19|20)\d{2})[-/.](\d{1,2})(?:[-/.](\d{1,2}))?", t)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        d = int(m.group(3)) if m.group(3) else None
        try:
            if d:
                return date(y, mo, d), "day", f"{y:04d}-{mo:02d}-{d:02d}"
            return date(y, mo, 1), "month", f"{y:04d}-{mo:02d}"
        except ValueError:
            return None, "none", ""

    # 2) WoS 形态: "2026 OCT 16" / "OCT 16" / "OCT" / "OCT 2026" / "JAN 29"
    toks = re.findall(r"[A-Za-z]+|\d{1,4}", t.upper())
    mon = None
    day = None
    year = None
    for tok in toks:
        if tok in MONTHS:
            mon = MONTHS[tok]
        elif re.fullmatch(r"\d{1,2}", tok) and day is None and int(tok) <= 31:
            day = int(tok)
        elif re.fullmatch(r"(19|20)\d{2}", tok):
            year = int(tok)
    if mon:
        y = year or y_hint
        if y:
            try:
                if day:
                    return date(y, mon, day), "day", f"{y:04d}-{mon:02d}-{day:02d}"
                return date(y, mon, 1), "month", f"{y:04d}-{mon:02d}"
            except ValueError:
                return None, "none", ""
        return None, "none", ""

    # 3) 纯年份
    m = re.fullmatch(r"((?:19|20)\d{2})", t)
    if m:
        y = int(m.group(1))
        return date(y, 1, 1), "year", f"{y:04d}"

    # 4) 含年份的其他形态（兜底取年）
    m = re.search(r"(19|20)\d{2}", t)
    if m and y_hint is None:
        y = int(m.group(0))
        return date(y, 1, 1), "year", f"{y:04d}"

    return None, "none", ""


def in_window(ds: str, start: date, end: date) -> bool | None:
    """判断规范化日期字符串是否落在 [start, end] 内。

    返回 True/False；粒度不足无法判定时返回 None。
    窗口边界与月界对齐时，月粒度可精确判定。
    """
    if not ds:
        return None
    parts = ds.split("-")
    try:
        if len(parts) == 3:
            d = date(int(parts[0]), int(parts[1]), int(parts[2]))
            return start <= d <= end
        if len(parts) == 2:
            y, mo = int(parts[0]), int(parts[1])
            month_start = date(y, mo, 1)
            # 月末
            if mo == 12:
                month_end = date(y, 12, 31)
            else:
                month_end = date(y, mo + 1, 1).fromordinal(
                    date(y, mo + 1, 1).toordinal() - 1)
            if month_end < start or month_start > end:
                return False
            if month_start >= start and month_end <= end:
                return True
            return None  # 月跨边界但窗口不对齐
        if len(parts) == 1:
            y = int(parts[0])
            ys, ye = date(y, 1, 1), date(y, 12, 31)
            if ye < start or ys > end:
                return False
            return None  # 年粒度：可能部分在窗口内
    except ValueError:
        return None
    return None


# ---------------------------------------------------------------- Excel 读写

def smart_read_excel(path, sheet=0, **kwargs):
    """读取 xls/xlsx，自动选择引擎。表头为第 0 行。"""
    import pandas as pd
    path = str(path)
    sheet = kwargs.get("sheet_name", sheet)
    if path.lower().endswith(".xls"):
        try:
            return pd.read_excel(path, sheet_name=sheet, dtype=str, engine="calamine")
        except Exception:
            return pd.read_excel(path, sheet_name=sheet, dtype=str, engine="xlrd")
    return pd.read_excel(path, sheet_name=sheet, dtype=str, engine="openpyxl")


def smart_read_excel_raw(path, sheet=0, **kwargs):
    """读取不带表头的原始网格。"""
    import pandas as pd
    path = str(path)
    sheet = kwargs.get("sheet_name", sheet)
    if path.lower().endswith(".xls"):
        try:
            return pd.read_excel(path, sheet_name=sheet, header=None, dtype=str, engine="calamine")
        except Exception:
            return pd.read_excel(path, sheet_name=sheet, header=None, dtype=str, engine="xlrd")
    return pd.read_excel(path, sheet_name=sheet, header=None, dtype=str, engine="openpyxl")


def write_excel(path, sheets: dict, index: bool = False):
    """写多 sheet 工作簿。sheets: {名称: DataFrame}。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    wb.remove(wb.active)
    head_fill = PatternFill("solid", fgColor="1F4E79")
    head_font = Font(color="FFFFFF", bold=True, size=10)
    for name, df in sheets.items():
        title = str(name)[:31]
        ws = wb.create_sheet(title)
        cols = list(df.columns)
        ws.append(cols)
        for c in range(1, len(cols) + 1):
            cell = ws.cell(row=1, column=c)
            cell.fill = head_fill
            cell.font = head_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        for row in df.itertuples(index=index):
            ws.append(list(row))
        for i, col in enumerate(cols, 1):
            width = 12
            try:
                lens = df[col].astype(str).str.len()
                if len(lens):
                    width = min(42, max(10, int(lens.quantile(0.9)) + 4))
            except Exception:
                pass
            if any(k in str(col) for k in ("题名", "摘要", "单位", "作者", "地址", "关键词", "匹配")):
                width = min(60, width + 14)
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    wb.save(str(path))
