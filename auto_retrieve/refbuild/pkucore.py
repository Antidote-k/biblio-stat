# -*- coding: utf-8 -*-
"""解析 2023 北大核心期刊表（OCR PDF）→ pkucore_journals.xlsx。

版式：每类“核心期刊表”以标题行开始，正文为 3 列（序号+刊名）布局；
序号位于 3 个固定 x 锚点，刊名逐字散排、可换行续排；
OCR 将 0 识别为 ()、序号可能拆块。解析后以“每类序号 1..N 连续”校验。
"""
from __future__ import annotations

import re
from collections import defaultdict
from pathlib import Path

import pdfplumber
import pandas as pd

HS_PREFIXES = ("A", "B", "C", "D", "F", "G", "H", "I", "J", "K")

_HEADER_RE = re.compile(r"^(.{2,50}?)核心期刊表[。.」\"'’”]*$")
_RANK_LINE_RE = re.compile(r"^([0-9()（）\s]{1,7}?)\s*([^\d()].*)$")
# 续行片段开头（换行残片，不是独立刊名）
_FRAG_RE = re.compile(r"^(学版|会?科学版|哲学社|社会科|人文社|社科版|自科版|工程版|自然科学版|社会科学版|哲学社会科学版|\.学版)")


# ---------------------------------------------------------------- 基础工具

def _fix_num(tok: str) -> int | None:
    t = tok.replace("()", "0").replace("（）", "0")
    t = t.replace("(", "0").replace(")", "0").replace("（", "0").replace("）", "0")
    t = re.sub(r"\s+", "", t)
    if not re.fullmatch(r"\d{1,3}", t):
        return None
    n = int(t)
    return n if 1 <= n <= 400 else None


def _cluster_lines(words, y_tol: float = 14.0):
    lines, cur, last = [], [], None
    for w in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if last is not None and abs(w["top"] - last) > y_tol:
            lines.append(cur)
            cur = []
            last = None
        cur.append(w)
        last = w["top"] if last is None else (last + w["top"]) / 2.0
    if cur:
        lines.append(cur)
    return lines


def _line_text(words) -> str:
    out, prev = "", None
    for w in sorted(words, key=lambda w: w["x0"]):
        t = w["text"]
        if prev is not None and (w["x0"] - prev) > 35 and not re.match(r"^[一-鿿]", t):
            out += " "
        out += t
        prev = w["x1"]
    return out


def _compact(s: str) -> str:
    s = re.sub(r"(?<=[一-鿿])[ \t]+(?=[一-鿿])", "", s)
    return re.sub(r"\s+", " ", s).strip()


def _anchors(body_words):
    num_xs = [w["x0"] for w in body_words if re.fullmatch(r"\d{1,3}", w["text"].strip())]
    if not num_xs:
        return None
    num_xs.sort()
    clusters = [[num_xs[0]]]
    for x in num_xs[1:]:
        if x - clusters[-1][-1] > 150:
            clusters.append([])
        clusters[-1].append(x)
    clusters.sort(key=len, reverse=True)
    anchors = sorted(c[0] for c in clusters[:3])
    return anchors if len(anchors) >= 2 else None


def _col_of(x0, anchors):
    """列边界取下一列序号锚点左侧 30pt 处（列内刊名到下一序号前换行）。"""
    for i in range(len(anchors) - 1):
        if x0 < anchors[i + 1] - 30:
            return i
    return len(anchors) - 1


# ---------------------------------------------------------------- 主解析

def parse_pkucore(pdf_path: Path) -> tuple[pd.DataFrame, dict]:
    entries = []          # {类目, 类目代码, 排名, 刊名}
    expected_n = {}       # 类目 -> 研究报告声明的 N
    cur_cat, cur_code = None, ""
    pending_expected = None
    research_buf = ""

    with pdfplumber.open(str(pdf_path)) as pdf:
        for page in pdf.pages:
            words = page.extract_words() or []
            if not words:
                continue
            research_buf = ""
            page_has_marker = False
            lines = _cluster_lines(words)

            # ---- 1) 逐行识别事件，划分 y 区段 ----
            # section: [y0, y1) 属于某类目表体
            sections = []   # (y0, y1, cat, code)
            cur_sec = None  # dict
            for lw in lines:
                txt = _compact(_line_text(lw))
                y0 = min(w["top"] for w in lw)
                y1 = max(w["bottom"] for w in lw)
                if "研究报告" in txt:
                    page_has_marker = True
                    m = re.search(r"取排在前面的(\d{1,3})种", txt)
                    if m:
                        pending_expected = int(m.group(1))
                    if cur_sec:
                        cur_sec["y1"] = y0
                        sections.append(cur_sec)
                        cur_sec = None
                    continue
                if "评审专家" in txt or "研究人员" in txt:
                    page_has_marker = True
                    if cur_sec:
                        cur_sec["y1"] = y0
                        sections.append(cur_sec)
                        cur_sec = None
                    continue
                m = _HEADER_RE.match(txt)
                if m:
                    label = m.group(1)
                    if len(label) < 2 or "说明" in label or "见" in label:
                        continue
                    cm = re.match(r"^([A-Z][A-Za-z0-9,/，、.KZ（）()\s\-]{0,12}?)(?=[一-鿿])", label)
                    code = cm.group(1).strip().strip("（）()、,， ") if cm else ""
                    # 去掉混入的页眉（如 A/K,Z 前缀）：取最后一个代码块
                    code_parts = re.findall(r"[A-Z][A-Za-z0-9]{0,6}", code)
                    if code_parts:
                        code = code_parts[-1] if len(code_parts) > 1 and len(code_parts[0]) > 2 else code
                    cat = label
                    if cat != cur_cat:
                        if cur_sec:
                            cur_sec["y1"] = y0
                            sections.append(cur_sec)
                        cur_cat, cur_code = cat, code
                        if pending_expected is not None:
                            expected_n[cat] = pending_expected
                            pending_expected = None
                    cur_sec = {"y0": y1, "y1": 10 ** 6, "cat": cur_cat, "code": cur_code}
                    continue
                # 普通行：若在研究区，累积
                if cur_sec is None:
                    research_buf += txt
                    mm = re.search(r"取排在前面的(\d{1,3})种", research_buf)
                    if mm:
                        pending_expected = int(mm.group(1))
                        research_buf = ""
            if cur_sec:
                cur_sec["y1"] = 10 ** 6
                sections.append(cur_sec)

            # ---- 2) 无表头续页：延续前一类目（研究页/专家名册页禁用，防止污染） ----
            if not sections and cur_cat and not page_has_marker:
                sections = [{"y0": 255, "y1": 10 ** 6, "cat": cur_cat, "code": cur_code}]

            # ---- 3) 每个区段按列解析条目 ----
            for sec in sections:
                sec_words = [w for w in words if sec["y0"] - 6 <= w["top"] < sec["y1"]]
                if len(sec_words) < 3:
                    continue
                anchors = _anchors(sec_words)
                if anchors is None:
                    width = max((w["x1"] for w in sec_words), default=2200)
                    anchors = [width * f for f in (0.12, 0.43, 0.73)]
                cols = defaultdict(list)
                for w in sec_words:
                    cols[_col_of(w["x0"], anchors)].append(w)
                for ci in sorted(cols):
                    pending: dict[int, list[str]] = {}
                    for lw in _cluster_lines(cols[ci]):
                        txt = _compact(_line_text(lw))
                        if not txt:
                            continue
                        if re.fullmatch(r"序号.*|刊\s*名.*|[♦*·•\-]+", txt):
                            continue
                        # 纯序号行：起新条目
                        if re.fullmatch(r"[0-9()（）\s]{1,7}", txt):
                            rank = _fix_num(txt)
                            if rank is not None:
                                pending.setdefault(rank, [])
                            continue
                        m = _RANK_LINE_RE.match(txt)
                        rank = _fix_num(m.group(1)) if m else None
                        if rank is not None:
                            pending.setdefault(rank, [])
                            if m.group(2).strip():
                                pending[rank].append(m.group(2).strip())
                        elif pending and not re.match(r"^\d", txt):
                            prev = "".join(pending[max(pending)])
                            # OCR 丢序号的整行刊名 → 作为新条目（rank = 上一 rank + 1）
                            lost_rank = (
                                prev
                                and not _FRAG_RE.match(txt)
                                and (max(pending) + 1) not in pending
                                and (
                                    (len(prev) < 8 and len(txt) >= 4)
                                    or (len(txt) >= 5 and re.search(r"(报|刊|志)$", prev) is not None)
                                )
                            )
                            if lost_rank:
                                pending[max(pending) + 1] = [txt]
                            else:
                                pending[max(pending)].append(txt)
                    for rank, parts in sorted(pending.items()):
                        name = "".join(parts)
                        name = re.sub(r"[·•\s\.。、]+$", "", name)
                        name = re.sub(r"^[·•\s\.。、]+", "", name)
                        name = name.replace(" ", "").replace("(", "").replace(")", "")
                        if name and len(name) >= 2:
                            entries.append({"类目": sec["cat"], "类目代码": sec["code"],
                                            "排名": rank, "刊名": name})

    df = pd.DataFrame(entries)
    if df.empty:
        return df, expected_n
    df = df.sort_values(["类目", "排名", "刊名"])
    df = df.drop_duplicates(subset=["类目", "刊名"], keep="first")
    df = df.drop_duplicates(subset=["类目", "排名"], keep="first")
    df = df.sort_values(["类目代码", "类目", "排名"]).reset_index(drop=True)
    df.insert(0, "序号", range(1, len(df) + 1))
    df["所在类目北核总数"] = df.groupby("类目")["排名"].transform("max")
    df["人文社科类目"] = df["类目代码"].apply(
        lambda c: "Y" if any(str(c).startswith(p) for p in HS_PREFIXES) else "N")
    return df, expected_n


def validate(df: pd.DataFrame, expected_n: dict | None = None) -> tuple[list[str], dict]:
    issues, stats = [], {}
    expected_n = expected_n or {}
    for cat, g in df.groupby("类目"):
        ranks = sorted(g["排名"].tolist())
        n = max(ranks) if ranks else 0
        miss = sorted(set(range(1, n + 1)) - set(ranks))
        stats[cat] = {"条数": len(g), "最大排名": n, "缺号": len(miss),
                      "报告声明N": expected_n.get(cat)}
        if miss:
            issues.append(f"[{cat}] 缺号 {len(miss)}: {miss[:10]}{'...' if len(miss) > 10 else ''}")
        if cat in expected_n and expected_n[cat] != n:
            issues.append(f"[{cat}] 与研究报告声明 N={expected_n[cat]} 不一致 (解析最大排名={n})")
        dups = g["刊名"].value_counts()
        dups = dups[dups > 1]
        if len(dups):
            issues.append(f"[{cat}] 重复刊名: {list(dups.index[:4])}")
    return issues, stats


