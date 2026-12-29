# -*- coding: utf-8 -*-
"""刊名/会议名匹配工具：ISSN 优先、规范名精确、模糊兜底。"""
from __future__ import annotations

import re
from difflib import SequenceMatcher

import pandas as pd

from .utils import norm_issn, norm_journal, norm_text


class JournalMatcher:
    """针对一张参照表的名称/ISSN 匹配器。

    参照表需含 刊名（或类似名称列），可选 ISSN/EISSN 列。
    """

    def __init__(self, ref: pd.DataFrame, name_cols: list[str],
                 issn_cols: list[str] | None = None, threshold: float = 0.86):
        self.threshold = threshold
        self.by_norm: dict[str, list[int]] = {}
        self.by_issn: dict[str, list[int]] = {}
        self.records = ref.to_dict("records")
        self.name_cols = name_cols
        for i, row in enumerate(self.records):
            for nc in name_cols:
                n = norm_journal(row.get(nc, ""))
                if n:
                    self.by_norm.setdefault(n, []).append(i)
            for ic in (issn_cols or []):
                v = norm_issn(row.get(ic, ""))
                if v and len(v) == 9:
                    self.by_issn.setdefault(v, []).append(i)

    def _fuzzy(self, key: str, top: int = 1):
        """模糊检索相似刊名，返回 [(idx, ratio)]。"""
        cands = []
        # 先用前缀快速剪枝
        prefix = key[:4]
        for k, idxs in self.by_norm.items():
            if not k:
                continue
            if k.startswith(prefix) or prefix.startswith(k[:4]) or k[:4] in key or key[:4] in k:
                r = SequenceMatcher(None, key, k).ratio()
                if r >= self.threshold:
                    for i in idxs:
                        cands.append((i, r))
        cands.sort(key=lambda x: -x[1])
        return cands[:top]

    def match(self, name: str, issn: str = "", eissn: str = "") -> list[dict]:
        """返回候选列表，每项 {row, 匹配方式, 相似度}。"""
        results = []
        for v in (norm_issn(issn), norm_issn(eissn)):
            if v and v in self.by_issn:
                for i in self.by_issn[v]:
                    results.append({"row": self.records[i], "匹配方式": "ISSN", "相似度": 1.0})
                if results:
                    return results
        n = norm_journal(name)
        if not n:
            return []
        if n in self.by_norm:
            for i in self.by_norm[n]:
                results.append({"row": self.records[i], "匹配方式": "刊名精确", "相似度": 1.0})
            return results
        for i, r in self._fuzzy(n):
            results.append({"row": self.records[i], "匹配方式": "刊名模糊", "相似度": round(r, 3)})
        return results

    def match_loose(self, name: str, tight: bool = False) -> list[dict]:
        """精确 + 子串包含 + 模糊（适用于小参照表，如 EI 中文刊/卓越计划）。

        tight=True 时仅接受长度接近的包含（避免 J. Mater. Sci. 误配 J. Mater. Sci. Technol.）。
        """
        res = self.match(name)
        if res:
            return res
        n = norm_journal(name)
        if len(n) < 4:
            return []
        out = []
        for k, idxs in self.by_norm.items():
            if not k or len(k) < 4:
                continue
            if k in n or n in k:
                ratio = min(len(k), len(n)) / max(len(k), len(n))
                if tight and ratio < 0.85:
                    continue
                for i in idxs:
                    out.append({"row": self.records[i], "匹配方式": "刊名包含",
                                "相似度": round(ratio, 3)})
        if out:
            return out
        return self._fuzzy(n)

    def match_prefix(self, name: str) -> list[dict]:
        """精确 + 前缀匹配（记录刊名以参照刊名开头，如 'Hangkong Xuebao/Acta …'）。"""
        res = self.match(name)
        if res:
            return res
        n = norm_journal(name)
        if len(n) < 4:
            return []
        out = []
        for k, idxs in self.by_norm.items():
            if len(k) >= 4 and n.startswith(k):
                for i in idxs:
                    out.append({"row": self.records[i], "匹配方式": "刊名前缀",
                                "相似度": round(len(k) / len(n), 3)})
        return out


def norm_conf_name(s: str) -> str:
    """会议名规范化：去标点/空格/年份，小写。"""
    t = norm_text(s).lower()
    t = re.sub(r"\b(19|20)\d{2}\b", " ", t)
    t = re.sub(r"[^a-z0-9一-鿿]+", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def squash(s: str) -> str:
    """去除全部空白/标点（用于紧凑比对，兼容 OCR 无空格文本）。"""
    return re.sub(r"[^a-z0-9一-鿿]+", "", norm_text(s).lower())
