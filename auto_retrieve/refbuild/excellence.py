# -*- coding: utf-8 -*-
"""解析中国科技期刊卓越行动计划（docx 入选项目 + doc 2025高起点新刊）→ excellence_journals.xlsx。"""
from __future__ import annotations

import re
from pathlib import Path

import pandas as pd
from docx import Document

TIER_BY_TABLE = {
    0: ("英文", "领军"),
    1: ("英文", "梯队"),
    2: ("中文", "领军"),
    3: ("中文", "梯队"),
    4: ("英文", "高起点新刊"),   # docx 表5
}


def parse_excellence_docx(path: Path) -> pd.DataFrame:
    doc = Document(str(path))
    rows = []
    for ti, table in enumerate(doc.tables):
        meta = TIER_BY_TABLE.get(ti)
        if not meta:
            continue
        lang, tier = meta
        for r in table.rows[1:]:
            cells = [c.text.strip() for c in r.cells]
            if len(cells) < 3 or not cells[1]:
                continue
            if lang == "英文" and len(cells) >= 4:
                cn, en = cells[1], cells[2]
            else:
                cn, en = cells[1], ""
            if not cn:
                continue
            rows.append({"语种": lang, "层级": tier, "中文刊名": cn,
                         "英文刊名": en, "来源": "卓越计划二期入选项目"})
    return pd.DataFrame(rows)


def parse_highstart_doc(path: Path) -> pd.DataFrame:
    """旧版 .doc：二进制流按 UTF-16LE 抽取文本后按行结构重组。"""
    data = Path(path).read_bytes()
    txt = data.decode("utf-16-le", errors="ignore")
    frags = re.findall(r"[一-鿿（）()、A-Za-z0-9　-〿．\.\-]{2,}", txt)
    # 拼接：英文刊名由多个词碎片组成，中文刊名、单位含中文
    items = []
    buf_en = []
    for f in frags:
        f = f.strip()
        if not f:
            continue
        if re.search(r"[一-鿿]", f):
            if buf_en:
                en = " ".join(buf_en)
                buf_en = []
                items.append({"en": en, "cn": f})
            else:
                items.append({"en": "", "cn": f})
        else:
            if items and items[-1]["cn"] and not items[-1].get("unit"):
                items[-1]["unit"] = f
            else:
                buf_en.append(f)
    rows = []
    for it in items:
        cn = it["cn"]
        if not cn or len(cn) < 3:
            continue
        if re.match(r"^(拟使用|申报|主管|按分组|2025|高起点|附件)", cn):
            continue
        if cn.endswith("（英文）") or cn.endswith("(英文)"):
            rows.append({"语种": "英文", "层级": "高起点新刊",
                         "中文刊名": cn, "英文刊名": it.get("en", ""),
                         "来源": "2025年度高起点新刊拟入选"})
    return pd.DataFrame(rows)


def parse_excellence(docx_path: Path, doc_path: Path | None = None) -> pd.DataFrame:
    frames = [parse_excellence_docx(docx_path)]
    if doc_path and Path(doc_path).exists():
        frames.append(parse_highstart_doc(doc_path))
    df = pd.concat(frames, ignore_index=True)
    df = df.drop_duplicates(subset=["中文刊名", "层级"], keep="first")
    return df.reset_index(drop=True)


