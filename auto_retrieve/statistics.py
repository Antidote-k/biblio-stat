# -*- coding: utf-8 -*-
"""步骤7：统计分析（对应工作计划“统计分析”部分）。"""
from __future__ import annotations

from pathlib import Path

import pandas as pd


def _count_table(df: pd.DataFrame, by: str, label: str) -> pd.DataFrame:
    d = df.copy()
    d[by] = d[by].fillna("（未识别）").astype(str).str.strip().replace("", "（未识别）")
    t = d.groupby(by, dropna=False).size().reset_index(name="发文量")
    t = t.sort_values("发文量", ascending=False).reset_index(drop=True)
    t.columns = [label, "发文量"]
    return t


def build_statistics(df: pd.DataFrame, hist_dir: Path | None = None) -> dict[str, pd.DataFrame]:
    """df 为去重+标注+定级后的总表。"""
    out = {}
    ja = df[df["文献类型"] == "JA"].copy()

    # 1 发文概况
    overview = []
    overview.append(("文献总量（去重后）", len(df)))
    for src, n in df["来源库"].value_counts().items():
        overview.append((f"其中 {src}", int(n)))
    overview.append(("期刊论文（JA）", len(ja)))
    overview.append(("会议论文（CA等）", len(df) - len(ja)))
    if "最高分区" in df.columns:
        for z in ("1", "2", "3", "4"):
            n = (df["最高分区"].astype(str) == z).sum()
            if n:
                overview.append((f"中科院{z}区", int(n)))
    if "顶级期刊（TOP期刊、领军期刊）" in df.columns:
        overview.append(("顶级期刊论文", int((df["顶级期刊（TOP期刊、领军期刊）"] == "是").sum())))
        imp_col = [c for c in df.columns if c.startswith("重要期刊")]
        if imp_col:
            overview.append(("重要期刊论文", int((df[imp_col[0]] == "是").sum())))
    out["01_发文概况"] = pd.DataFrame(overview, columns=["指标", "数值"])

    # 2/3 各学院顶级/重要期刊发文量
    if "标注学院" in df.columns:
        top_col = "顶级期刊（TOP期刊、领军期刊）"
        imp_col = [c for c in df.columns if c.startswith("重要期刊")]
        if top_col in df.columns:
            t = df[df[top_col] == "是"]
            out["02_各学院顶级期刊发文量"] = _count_table(t, "标注学院", "学院/二级单位")
        if imp_col:
            t = df[df[imp_col[0]] == "是"]
            out["03_各学院重要期刊发文量"] = _count_table(t, "标注学院", "学院/二级单位")

    # 4 高被引与热点论文
    hc = df[(df.get("高被引", pd.Series(dtype=str)).astype(str).str.upper() == "Y") |
            (df.get("热点论文", pd.Series(dtype=str)).astype(str).str.upper() == "Y")]
    cols4 = [c for c in ("记录ID", "来源库", "题名", "第一作者", "标注学院", "刊名",
                         "发表时间", "被引次数", "高被引", "热点论文", "最高分区") if c in hc.columns]
    out["04_高被引与热点论文"] = hc[cols4].reset_index(drop=True)

    # 5 JA 发文机构分布
    if len(ja):
        org = ja["第一作者单位"].astype(str).str.strip()
        out["05_JA发文机构分布"] = _count_table(ja.assign(_org=org), "_org", "第一作者单位")

    # 6 JA 在各检索系统分布
    if len(ja):
        out["06_JA检索系统分布"] = _count_table(ja, "来源库", "检索系统")

    # 7 JA 发文学科分布
    if len(ja) and "学科原值" in ja.columns:
        out["07_JA学科分布"] = _count_table(ja.assign(_sub=ja["学科原值"].fillna("").replace("", "（未标注）")),
                                "_sub", "学科")

    # 8 发文期刊分布（北大核心）—— 10 篇以上
    if "北大核心排名" in df.columns:
        core = df[pd.to_numeric(df["北大核心排名"], errors="coerce").notna()].copy()
        if len(core):
            t = core.groupby("刊名", dropna=False).size().reset_index(name="发文量")
            t = t.sort_values("发文量", ascending=False)
            meta = core.drop_duplicates("刊名").set_index("刊名")
            t["北大核心排名"] = t["刊名"].map(meta["北大核心排名"])
            t["所在类目北核总数"] = t["刊名"].map(meta["所在类目北核总数"])
            t["北大核心占比"] = t["刊名"].map(meta["北大核心占比"])
            out["08_发文期刊分布_北大核心"] = t.reset_index(drop=True)
            out["08b_北大核心10篇以上期刊"] = t[t["发文量"] >= 10].reset_index(drop=True)

        # 9 北大核心前30%期刊分布
        top30 = core[core["北大核心前30%"] == "是"]
        if len(top30):
            t9 = top30.groupby("刊名", dropna=False).size().reset_index(name="发文量")
            t9 = t9.sort_values("发文量", ascending=False)
            out["09_北大核心前30%期刊分布"] = t9.reset_index(drop=True)

    # 10 发文期刊分布（国际检索系统）
    intl = df[df["来源库"] != "CNKI"]
    if len(intl):
        t10 = intl.groupby("刊名", dropna=False).size().reset_index(name="发文量")
        t10 = t10.sort_values("发文量", ascending=False)
        meta = intl.drop_duplicates("刊名").set_index("刊名")
        t10["来源库"] = t10["刊名"].map(meta["来源库"])
        t10["最高分区"] = t10["刊名"].map(meta.get("最高分区", pd.Series(dtype=str)))
        out["10_发文期刊分布_国际检索"] = t10.reset_index(drop=True)

    # 11 主要发文会议
    conf = df[(df["文献类型"] != "JA") & (df["会议名称"].astype(str).str.len() > 0)]
    if len(conf):
        t11 = conf.groupby("会议名称").size().reset_index(name="发文量")
        t11 = t11.sort_values("发文量", ascending=False)
        meta = conf.drop_duplicates("会议名称").set_index("会议名称")
        t11["CCF会议评级"] = t11["会议名称"].map(meta.get("CCF会议评级", pd.Series(dtype=str)))
        out["11_主要发文会议"] = t11.reset_index(drop=True)

    # 12 JA 中科院分区分布
    if len(ja) and "最高分区" in ja.columns:
        z = ja.copy()
        z["_z"] = z["最高分区"].map(
            lambda v: f"{v}区" if str(v) in ("1", "2", "3", "4") else "未分区/不适用")
        out["12_JA中科院分区分布"] = _count_table(z, "_z", "分区")

    # 13 各学院 JA 中科院分区分布
    if len(ja) and "标注学院" in ja.columns and "最高分区" in ja.columns:
        z = ja.copy()
        z["标注学院"] = z["标注学院"].fillna("（未识别）").replace("", "（未识别）")
        z["_z"] = z["最高分区"].map(
            lambda v: f"{v}区" if str(v) in ("1", "2", "3", "4") else "未分区/不适用")
        pivot = pd.pivot_table(z, index="标注学院", columns="_z", aggfunc="size",
                               fill_value=0)
        pivot["合计"] = pivot.sum(axis=1)
        pivot = pd.concat([pivot, pivot.sum(axis=0).rename("合计").to_frame().T])
        out["13_各学院JA分区分布"] = pivot.reset_index(names="学院")

    # 14 中科院1区TOP论文
    if "最高分区" in df.columns:
        t14 = df[(df["最高分区"].astype(str) == "1")
                 & (df["是否TOP"].astype(str).isin(["是", "Y", "y"]))]
        cols14 = [c for c in ("记录ID", "来源库", "题名", "第一作者", "标注学院", "刊名",
                              "发表时间", "DOI", "被引次数") if c in t14.columns]
        out["14_中科院1区TOP论文"] = t14[cols14].reset_index(drop=True)

    # 15 历年发文数据对比
    rows = []
    cur = {"年份": "本年度（本库）", "总量": len(df), "SCI": int((df["来源库"] == "SCI").sum()),
           "EI": int((df["来源库"] == "EI").sum()), "CNKI": int((df["来源库"] == "CNKI").sum())}
    rows.append(cur)
    if hist_dir and Path(hist_dir).exists():
        for p in sorted(Path(hist_dir).glob("*.xlsx")):
            try:
                hd = pd.read_excel(str(p), engine="openpyxl", dtype=str)
                rows.append({"年份": p.stem, "总量": len(hd),
                             "SCI": int((hd.get("来源库", "") == "SCI").sum()) if "来源库" in hd.columns else "",
                             "EI": int((hd.get("来源库", "") == "EI").sum()) if "来源库" in hd.columns else "",
                             "CNKI": int((hd.get("来源库", "") == "CNKI").sum()) if "来源库" in hd.columns else ""})
            except Exception:  # noqa: BLE001
                rows.append({"年份": p.stem, "总量": "读取失败", "SCI": "", "EI": "", "CNKI": ""})
    else:
        rows.append({"年份": "往年（可将往年总表放入 历史数据/ 目录自动对比）",
                     "总量": "", "SCI": "", "EI": "", "CNKI": ""})
    out["15_历年发文数据对比"] = pd.DataFrame(rows)
    return out
