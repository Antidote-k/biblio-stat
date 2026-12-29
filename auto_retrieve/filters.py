# -*- coding: utf-8 -*-
"""步骤2-4：筛选单位、筛选时间、三层去重。"""
from __future__ import annotations

import re
from datetime import date

import pandas as pd

from .utils import in_window, is_cauc_affil, norm_doi, norm_title, parse_date_any


# ---------------------------------------------------------------- 步骤2 筛选单位

def filter_affiliation(df: pd.DataFrame, strict: bool = True) -> tuple[pd.DataFrame, pd.DataFrame]:
    """保留第一作者第一署名单位为我校的记录。返回 (保留, 剔除明细)。"""
    flags_first, flags_any, shown = [], [], []
    for _, r in df.iterrows():
        first_aff = str(r["第一作者单位"] or "")
        all_aff = str(r["全部单位"] or "")
        flags_first.append(is_cauc_affil(first_aff))
        flags_any.append(is_cauc_affil(all_aff))
        shown.append(first_aff if first_aff else all_aff[:120])
    df = df.copy()
    df["_第一单位我校"] = flags_first
    df["_任一单位我校"] = flags_any
    df["_单位摘录"] = shown

    if strict:
        keep = df[df["_第一单位我校"]].copy()
    else:
        keep = df[df["_任一单位我校"]].copy()
    keep["第一单位命中"] = keep["_第一单位我校"].map({True: "Y", False: "N(他处含我校)"})
    drop = df[~df.index.isin(keep.index)].copy()
    drop["剔除原因"] = drop.apply(
        lambda r: "全文单位均未出现我校" if not r["_任一单位我校"] else "我校非第一署名单位", axis=1)
    keep = keep.drop(columns=["_第一单位我校", "_任一单位我校"])
    cols_drop = ["记录ID", "来源库", "题名", "第一作者", "第一作者单位", "全部单位",
                 "剔除原因", "_单位摘录", "DOI", "唯一标识", "文件来源", "原始行号"]
    return keep, drop[cols_drop]


# ---------------------------------------------------------------- 步骤3 筛选时间

def resolve_dates(df: pd.DataFrame, start: date, end: date,
                  keep_imprecise: bool = True) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """解析发表时间并按窗口过滤。

    返回 (保留, 剔除明细, 补充时间表)。
    发表时间（导出值）优先；缺失/不精确时用 补充时间 字段补充，并登记补充时间表。
    """
    eff, prec, need = [], [], []
    for _, r in df.iterrows():
        raw = r["发表时间原值"]
        year_hint = r["年份"] if r["年份"] else ""
        d, p, s = parse_date_any(raw, year_hint)
        note = ""
        if p in ("none",) or (p == "year"):
            # 尝试补充时间（如 SCI Early Access Date）
            d2, p2, s2 = parse_date_any(r["补充时间"], year_hint)
            if p2 in ("day", "month"):
                d, p, s = d2, p2, s2
                note = f"由补充字段推定（原值:{raw or '空'}）"
            elif p == "year":
                note = f"仅年粒度（原值:{raw or '空'}）"
            elif p == "none":
                # 年份字段兜底
                d3, p3, s3 = parse_date_any(year_hint)
                if p3 == "year":
                    d, p, s = d3, p3, s3
                    note = f"仅年份可得（原值:{raw or '空'}）"
                else:
                    note = f"导出数据无发表时间（原值:{raw or '空'}）"
        eff.append(s)
        prec.append(p)
        need.append(note)

    df = df.copy()
    df["发表时间"] = eff
    df["发表时间精度"] = prec
    df["_时间备注"] = need

    verdicts = [in_window(s, start, end) for s in eff]
    df["_时间判定"] = verdicts

    keep_mask = []
    for v, p in zip(verdicts, prec):
        if v is True:
            keep_mask.append(True)
        elif v is False:
            keep_mask.append(False)
        else:  # None：粒度不足
            keep_mask.append(keep_imprecise)
    df["_保留"] = keep_mask

    kept = df[df["_保留"]].drop(columns=["_保留"]).copy()
    dropped = df[~df["_保留"]].copy()
    dropped["剔除原因"] = dropped["_时间判定"].map(
        {False: f"发表时间不在窗口 {start}~{end} 内"})
    dropped["剔除原因"] = dropped["剔除原因"].fillna("时间粒度不足且未启用保留")

    # 补充时间表：精度不足 / 需人工核验的记录
    supp = df[df["_时间备注"].astype(str).str.len() > 0].copy()
    supp["处理建议"] = supp["_时间备注"].map(
        lambda s: "去 SCI/EI/CNKI 数据库查 Publication date；无则查出版社官网；再无以原文为准"
        if "无发表时间" in str(s) or "仅年" in str(s) else "核对导出时间与在线出版时间")
    supp_cols = ["记录ID", "来源库", "题名", "第一作者", "刊名", "DOI", "唯一标识",
                 "发表时间原值", "补充时间", "发表时间", "发表时间精度", "_时间备注",
                 "处理建议", "文件来源", "原始行号"]
    supp = supp[supp_cols].rename(columns={"_时间备注": "备注"})

    keep_cols = [c for c in df.columns if not c.startswith("_")]
    return kept[keep_cols], dropped[["记录ID", "来源库", "题名", "发表时间原值",
                                     "发表时间", "年份", "DOI", "唯一标识",
                                     "剔除原因", "文件来源", "原始行号"]], supp


# ---------------------------------------------------------------- 步骤4 去重

def _dedup_keys(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["_doi"] = df["DOI"].map(norm_doi)
    df["_title"] = df["题名"].map(norm_title)
    df["_ty"] = df["_title"] + "|" + df["年份"].astype(str)
    # 第一作者姓 + 年份（跨语种弱匹配）
    def _surname(x):
        x = str(x or "").strip()
        return re.split(r"[,，\s]", x)[0].lower()[:12]
    df["_au"] = df["第一作者"].map(_surname) + "|" + df["年份"].astype(str)
    return df


def _mark_dups(df: pd.DataFrame, key_cols: list[str]) -> pd.Series:
    """返回布尔：该行是重复项（组内非首行）。"""
    key = df[key_cols[0]].astype(str)
    for c in key_cols[1:]:
        key = key + "‖" + df[c].astype(str)
    mask_empty = (key.str.replace("‖", "", regex=False).str.strip() == "")
    dup = key.duplicated(keep="first") & ~mask_empty
    return dup


def _cross_dup(a: pd.DataFrame, b: pd.DataFrame, key_cols: list[str]) -> pd.Series:
    """b 中与 a 命中相同键的行 → True（应去除）。"""
    keys_a = set()
    for _, r in a.iterrows():
        parts = [str(r.get(c, "")) for c in key_cols]
        if all(p and p != "nan" for p in parts[:1]):
            keys_a.add("‖".join(parts))
    hit = []
    for _, r in b.iterrows():
        parts = [str(r.get(c, "")) for c in key_cols]
        hit.append("‖".join(parts) in keys_a)
    return pd.Series(hit, index=b.index)


# 去重保留优先级：SCI > SSCI > EI > CPCI > 其他
SOURCE_PRIORITY = {"SCI": 0, "SSCI": 1, "EI": 2, "CPCI": 3}


def dedup_all(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """三层去重，返回各结果表。键优先级：DOI > 题名+年 > 题名。"""
    d = _dedup_keys(df)
    out = {}

    def _dedup_within(sub: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
        sub = _dedup_keys(sub)
        sub["_pri"] = sub["来源库"].map(SOURCE_PRIORITY).fillna(9).astype(int)
        sub = sub.sort_values(["_pri", "记录ID"], kind="stable")
        dup = pd.Series(False, index=sub.index)
        for keys in (["_doi"], ["_ty"], ["_title"]):
            dup = dup | _mark_dups(sub, keys)
        sub["_dup"] = dup
        return sub[~sub["_dup"]].copy(), sub[sub["_dup"]].copy()

    # ---- 第一层：SCI/EI ----
    sci = d[d["来源库"] == "SCI"].copy()
    ei = d[d["来源库"] == "EI"].copy()
    sci_c, sci_dup = _dedup_within(sci)
    ei_c, ei_dup = _dedup_within(ei)
    ei_c["_dup"] = False
    for keys in (["_doi"], ["_ty"], ["_title"]):
        ei_c = ei_c.copy()
        ei_c["_dup"] = ei_c["_dup"] | _cross_dup(sci_c, ei_c, keys)
    ei_cross_dup = ei_c[ei_c["_dup"]]
    ei_cross_keep = ei_c[~ei_c["_dup"]]
    out["04a_SCI-EI去重"] = {
        "重复项": pd.concat([sci_dup, ei_dup, ei_cross_dup]),
        "SCI去重后": sci_c,
        "SCI+EI去重后": pd.concat([sci_c, ei_cross_keep]),
    }

    # ---- 第二层：国际检索（SCI+EI+CPCI+SSCI）----
    intl = d[d["来源库"] != "CNKI"].copy()
    intl_c, intl_dup = _dedup_within(intl)
    cpci = intl_c[intl_c["来源库"] == "CPCI"]
    ssci = intl_c[intl_c["来源库"] == "SSCI"]
    out["04b_国际检索去重"] = {
        "重复项": intl_dup,
        "去重后": intl_c,
        "CPCI去重后": cpci,
        "SSCI去重后": ssci,
    }

    # ---- 第三层：中外文 ----
    cn = d[d["来源库"] == "CNKI"].copy()
    cn_c, cn_dup = _dedup_within(cn)
    fr = intl_c.copy()
    # 跨语种：DOI 精确匹配
    fr["_dup"] = _cross_dup(cn_c, fr, ["_doi"])
    cross = fr[fr["_dup"]]
    fr_keep = fr[~fr["_dup"]]
    out["04c_中外文去重"] = {
        "重复项": pd.concat([cn_dup, cross]),
        "中文去重后": cn_c,
        "外文去重后": fr_keep,
        "中外文去重后": pd.concat([cn_c, fr_keep]),
    }

    # ---- 总体 ----
    master = pd.concat([cn_c, fr_keep])
    out["04d_去重总体"] = {"去重总体表": master}
    return out


def clean_cols(df: pd.DataFrame) -> pd.DataFrame:
    """去掉内部辅助列。"""
    drop = [c for c in df.columns if c.startswith("_")]
    return df.drop(columns=drop, errors="ignore")
