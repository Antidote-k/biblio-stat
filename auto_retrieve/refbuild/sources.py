# -*- coding: utf-8 -*-
"""标准化中科院分区升级版与 EI 收录中文刊 → cas_partition.xlsx / ei_chinese_journals.xlsx。"""
from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

from ..utils import norm_issn, norm_journal, smart_read_excel


def build_cas(path: Path) -> pd.DataFrame:
    """大类+小类合并，取大类/小类中的最高分区（数值最小）。"""
    xl = pd.ExcelFile(str(path), engine="openpyxl")
    big = smart_read_excel(path, "大类")
    small = smart_read_excel(path, "小类")
    big.columns = ["刊名", "ISSN", "EISSN", "综述期刊", "OA", "数据库收录",
                   "大类学科", "大类学科英文", "大类分区", "Top期刊"]
    small.columns = ["刊名", "ISSN", "EISSN", "综述期刊", "OA", "Editions",
                     "小类学科", "小类学科中文", "小类分区"]
    for c in ("ISSN", "EISSN"):
        big[c] = big[c].map(norm_issn)
        small[c] = small[c].map(norm_issn)

    def _pmin(s):
        vals = pd.to_numeric(s, errors="coerce").dropna()
        return int(vals.min()) if len(vals) else None

    agg_small = small.groupby(["刊名"], as_index=False).agg(
        小类分区最高=("小类分区", _pmin),
        小类学科=("小类学科中文", lambda s: "；".join(sorted({x for x in s if x and x == x})[:6])),
    )
    small_by_issn = small.groupby(["ISSN"], as_index=False).agg(
        小类分区最高=("小类分区", _pmin))
    small_by_eissn = small.groupby(["EISSN"], as_index=False).agg(
        小类分区最高=("小类分区", _pmin))

    big["大类分区"] = pd.to_numeric(big["大类分区"], errors="coerce")
    out = big.merge(agg_small, on="刊名", how="left")
    # ISSN 兜底合并
    out = out.merge(small_by_issn, on="ISSN", how="left", suffixes=("", "_i"))
    out = out.merge(small_by_eissn, on="EISSN", how="left", suffixes=("", "_e"))
    out["小类分区最高"] = out["小类分区最高"].fillna(out["小类分区最高_i"]).fillna(out["小类分区最高_e"])

    def _best(r):
        vals = [v for v in (r["大类分区"], r["小类分区最高"]) if pd.notna(v)]
        return int(min(vals)) if vals else None

    out["最高分区"] = out.apply(_best, axis=1)
    out["是否TOP"] = out["Top期刊"].map(lambda x: "Y" if str(x).strip().upper() == "Y" else "N")
    out["刊名规范"] = out["刊名"].map(norm_journal)
    out["ISSN规范"] = out["ISSN"]
    out["EISSN规范"] = out["EISSN"]
    cols = ["刊名", "刊名规范", "ISSN规范", "EISSN规范", "大类学科", "小类学科",
            "大类分区", "小类分区最高", "最高分区", "是否TOP", "数据库收录"]
    out = out[cols].drop_duplicates(subset=["刊名规范", "ISSN规范"], keep="first")
    return out.reset_index(drop=True)


def build_ei_chinese(path: Path) -> pd.DataFrame:
    df = smart_read_excel(path, "CHINESE JRS on SERIALS LIST")
    df.columns = [str(c).strip() for c in df.columns]
    # 实际表头在第 1 行（第 0 行是版本说明）
    if "CHINESE TITLE (中文刊名)" not in df.columns:
        raw = pd.read_excel(str(path), sheet_name="CHINESE JRS on SERIALS LIST",
                            header=None, dtype=str, engine="openpyxl")
        cols = [str(x) for x in raw.iloc[1].tolist()]
        df = raw.iloc[2:].copy()
        df.columns = cols
    rename = {
        "PRINT ISSN": "印刷版ISSN", "ONLINE ISSN": "网络版ISSN",
        "CHINESE TITLE (中文刊名)": "中文刊名",
        "TRANSLITERATED TITLE (刊名翻译)": "刊名拼音",
        "ENGLISH/TRANSLATED TITLE (英文刊名)": "英文刊名",
        "LANGUAGE (语言)": "语言",
        "Ei 2026 INDEXING STATUS (2026年Ei收录状况)": "收录状态",
    }
    df = df.rename(columns=rename)
    keep = [c for c in rename.values() if c in df.columns]
    df = df[keep].copy()
    df["中文刊名规范"] = df["中文刊名"].map(norm_journal)
    df = df[df["中文刊名"].notna() & (df["中文刊名"].astype(str).str.len() >= 2)]
    return df.reset_index(drop=True)


