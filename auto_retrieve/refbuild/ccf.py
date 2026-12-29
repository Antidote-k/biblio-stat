# -*- coding: utf-8 -*-
"""解析 CCF 推荐国际学术会议和期刊目录 PDF → ccf_catalog.xlsx。

结构：按领域分节（页眉“（领域名）”），节内按“一、A 类 / 二、B 类 / 三、C 类”分档；
期刊表头为“序号 期刊简称 期刊全称 出版社 网址”，会议表头为“序号 会议简称 会议全称 …”。
本项目只需 A/B 类会议（也保留期刊与 C 类供参考）。
"""
from __future__ import annotations

import re
from pathlib import Path

import pdfplumber
import pandas as pd

from .pkucore import _cluster_lines, _compact, _line_text

_GRADE_RE = re.compile(r"^[一二三四]、\s*([ABC])\s*类")
_KIND_RE = re.compile(r"^中国计算机学会推荐国际学术(期刊|会议)")
_FIELD_RE = re.compile(r"^[（(]([^）)]+)[）)]$")
_ENTRY_RE = re.compile(r"^(\d{1,3})\s+(\S{1,40}?)\s+(.+)$")


def parse_ccf(pdf_path: Path) -> pd.DataFrame:
    rows = []
    kind = ""
    field = ""
    grade = ""
    with pdfplumber.open(str(pdf_path)) as pdf:
        for page in pdf.pages:
            words = page.extract_words() or []
            if not words:
                continue
            for lw in _cluster_lines(words, y_tol=13):
                txt = _compact(_line_text(lw))
                if not txt:
                    continue
                flat = txt.replace(" ", "")
                m = _KIND_RE.match(flat)
                if m:
                    kind = "会议" if m.group(1) == "会议" else "期刊"
                    # 同行可能带领域
                    mm = re.search(r"[（(]([^）)]+)[）)]", flat)
                    field = mm.group(1).strip() if mm else ""
                    continue
                m = _FIELD_RE.match(flat)
                if m and kind:
                    field = m.group(1).strip()
                    continue
                m = _GRADE_RE.match(flat)
                if m:
                    grade = m.group(1)
                    continue
                if not kind or not grade:
                    continue
                if re.match(r"^(序号|网址|出版社|中国计算机学会|注[:：])", txt):
                    continue
                m = _ENTRY_RE.match(txt)
                if m:
                    no, short = m.group(1), m.group(2).strip()
                    rest = m.group(3).strip()
                    if not re.match(r"^[A-Za-z0-9\-&/（）()\.]+$", short):
                        short, full = "", m.group(2) + " " + rest
                    else:
                        full = rest
                    full = re.split(r"https?://", full)[0].strip()
                    full = re.sub(r"\s+(ACM|IEEE|USENIX|Springer|Elsevier|CCF|FME|ISOC|PsychologyPress|JournalsOxford|Medknow|MIT|Press)\s*$", "", full).strip()
                    rows.append({
                        "类别": kind, "领域": field, "等级": grade,
                        "序号": int(no), "简称": short, "全称": full,
                    })
                elif rows and not re.match(r"^\d", txt) and len(txt) > 3:
                    # 全称换行续排
                    if rows[-1]["类别"] == kind and rows[-1]["等级"] == grade:
                        txt2 = re.split(r"https?://", txt)[0].strip()
                        txt2 = re.sub(r"\s+(ACM|IEEE|USENIX|Springer|Elsevier|CCF|FME|ISOC)\s*$", "", txt2).strip()
                        if txt2:
                            rows[-1]["全称"] = (rows[-1]["全称"] + " " + txt2).strip()
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df = df.drop_duplicates(subset=["类别", "领域", "等级", "序号"], keep="first")
    df = df.sort_values(["类别", "领域", "等级", "序号"]).reset_index(drop=True)
    return df


