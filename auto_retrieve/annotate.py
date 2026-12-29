# -*- coding: utf-8 -*-
"""步骤5：标注学院、第一作者（中文+拼音）、中科院分区、学科。"""
from __future__ import annotations

import re
from pathlib import Path

import pandas as pd
from pypinyin import lazy_pinyin

from .matching import JournalMatcher
from .utils import norm_text

# 学院别名：单位文本片段 → 校机构名（与全校名单一致）
COLLEGE_ALIASES: dict[str, str] = {
    "航空工程学院": "航空工程学院",
    "航空工程": "航空工程学院",
    "aeronaut": "航空工程学院",
    "aeronautical engineering": "航空工程学院",
    "aviation engineering": "航空工程学院",
    "coll aeronaut engn": "航空工程学院",
    "电子信息与自动化学院": "电子信息与自动化学院",
    "electronic information and automation": "电子信息与自动化学院",
    "elect informat & automat": "电子信息与自动化学院",
    "空中交通管理学院": "空中交通管理学院",
    "air traffic management": "空中交通管理学院",
    "理学院": "理学院",
    "college of science": "理学院",
    "coll sci": "理学院",
    "交通科学与工程学院": "交通科学与工程学院",
    "transportation science and engineering": "交通科学与工程学院",
    "安全科学与工程学院": "安全科学与工程学院",
    "safety science and engineering": "安全科学与工程学院",
    "计算机与人工智能学院": "计算机与人工智能学院",
    "computer science and artificial intelligence": "计算机与人工智能学院",
    "comput sci": "计算机与人工智能学院",
    "经济与管理学院": "经济与管理学院",
    "economics and management": "经济与管理学院",
    "外国语学院": "外国语学院",
    "foreign languages": "外国语学院",
    "马克思主义学院": "马克思主义学院",
    "marxism": "马克思主义学院",
    "中欧航空工程师学院": "中欧航空工程师学院",
    "sino-european institute of aviation engineering": "中欧航空工程师学院",
    "sino european": "中欧航空工程师学院",
    "飞行分校": "飞行分校",
    "flight college": "飞行分校",
    "朝阳飞行学院": "飞行分校朝阳飞行学院",
    "内蒙古飞行学院": "飞行分校内蒙古飞行学院",
    "人文社会科学学院": "人文社会科学学院(法学院)",
    "法学院": "人文社会科学学院(法学院)",
    "humanities and social sciences": "人文社会科学学院(法学院)",
    "体育工作部": "体育工作部",
    "physical education": "体育工作部",
    "科技创新研究院": "科技创新研究院",
    "science and technology innovation": "科技创新研究院",
    "工程技术训练中心": "工程技术训练中心",
    "engineering technology training": "工程技术训练中心",
    "航空服务与安防管理学院": "航空服务与安防管理学院",
    "aviation service": "航空服务与安防管理学院",
    "继续教育学院": "继续教育学院",
    "图书馆": "图书馆",
    "学报编辑部": "学报编辑部",
    "journal editorial": "学报编辑部",
    "研究生院": "研究生院",
    "职业技术学院": "职业技术学院",
    "卓越国际学院": "卓越国际学院",
    "杰普逊": "天津杰普逊国际飞行学院有限公司",
    "中航大（天津）产业发展": "中航大（天津）产业发展有限公司",
    "科技园": "中航大（天津）科技园有限公司",
    "天翔": "新疆天翔航空学院有限公司",
}


def load_roster(path: Path) -> pd.DataFrame:
    if Path(path).suffix.lower() == ".csv":
        df = pd.read_csv(path, dtype=str, encoding="utf-8-sig", usecols=["姓名","校机构"]).fillna("")
    else:
        df = pd.read_excel(str(path), sheet_name=0, dtype=str, engine="openpyxl")
        if not {"姓名","校机构"} <= set(df.columns):
            df.columns = ["姓名", "性别", "校机构"]
    df = df.dropna(subset=["姓名"]).copy()
    df["姓名"] = df["姓名"].str.strip()
    df["拼音"] = df["姓名"].map(lambda n: " ".join(lazy_pinyin(n)))
    df["拼音紧"] = df["姓名"].map(lambda n: "".join(lazy_pinyin(n)))
    df["姓拼音"] = df["姓名"].map(lambda n: "".join(lazy_pinyin(n[0])) if n else "")
    df["名拼音"] = df["姓名"].map(lambda n: "".join(lazy_pinyin(n[1:])) if len(n) > 1 else "")
    return df


def guess_college(affil: str, roster: pd.DataFrame) -> tuple[str, str]:
    """从单位文本推断学院。返回 (学院, 匹配依据)。"""
    t = norm_text(affil).lower()
    if not t:
        return "", ""
    # 直接中文匹配
    for alias, college in COLLEGE_ALIASES.items():
        if re.search(r"[一-鿿]", alias):
            if alias in affil:
                return college, f"单位文本含「{alias}」"
    for alias, college in COLLEGE_ALIASES.items():
        if not re.search(r"[一-鿿]", alias) and alias in t:
            return college, f"单位文本含「{alias}」"
    return "", ""


def match_person(name_raw: str, roster: pd.DataFrame) -> list[dict]:
    """把 'Wu, Yifei' / '吴宇飞' 匹配到名单。返回候选。"""
    t = norm_text(name_raw)
    if not t:
        return []
    # 中文名直配
    if re.search(r"[一-鿿]", t):
        cn = re.sub(r"[^\u4e00-\u9fff]", "", t)
        hits = roster[roster["姓名"] == cn]
        return [{"姓名": r["姓名"], "校机构": r["校机构"], "拼音": r["拼音"], "方式": "中文精确"}
                for _, r in hits.iterrows()]
    # 拼音名："Last, First" 或 "Last, F." 或 "Last First"
    t2 = t.replace(".", " ")
    if "," in t2:
        last, given = t2.split(",", 1)
    else:
        parts = t2.split()
        last, given = (parts[0], " ".join(parts[1:])) if len(parts) >= 2 else (parts[0], "")
    last = re.sub(r"[^a-z]", "", last.lower())
    given = re.sub(r"[^a-z]", "", given.lower())
    if not last:
        return []
    cand = roster[roster["姓拼音"] == last]
    score_map: dict[int, float] = {}
    if given:
        exact = cand[cand["名拼音"] == given]
        if len(exact):
            cand = exact
            score_map = {i: 1.0 for i in exact.index}
        elif len(given) >= 2:
            init = cand[cand["名拼音"].str.startswith(given, na=False)]
            def _abbr_ok(p):
                return p and given == "".join(w[0] for w in re.findall(r"[a-z]+", p))
            abbr = cand[cand["名拼音"].map(_abbr_ok)]
            for i in init.index:
                score_map[i] = 0.8
            for i in abbr.index:
                score_map.setdefault(i, 0.9)
            if len(init) or len(abbr):
                cand = pd.concat([init, abbr]).drop_duplicates()
            else:
                cand = cand[cand["名拼音"].str.len() <= 2]
    if len(cand) > 6:
        cand = cand.head(6)
    out = []
    for i, r in cand.iterrows():
        score = score_map.get(i, 0.5)
        out.append({"姓名": r["姓名"], "校机构": r["校机构"], "拼音": r["拼音"],
                    "方式": f"拼音匹配({score:.1f})"})
    return out


def annotate(df: pd.DataFrame, roster: pd.DataFrame,
             cas_matcher: JournalMatcher | None) -> tuple[pd.DataFrame, pd.DataFrame]:
    """标注主表 + 待人工复核表。"""
    review_rows = []
    cols = {c: [] for c in ("标注学院", "学院匹配依据", "第一作者中文", "第一作者拼音",
                            "作者匹配状态", "大类学科", "小类学科", "大类分区", "小类分区",
                            "最高分区", "是否TOP")}
    for _, r in df.iterrows():
        # --- 学院 ---
        college, basis = guess_college(str(r["第一作者单位"]), roster)
        person_raw = str(r["第一作者全名"]) or str(r["第一作者"])
        cands = match_person(person_raw, roster)
        # 仅当人员唯一命中（或拼音完全一致且校机构唯一）时才用名单回填学院
        confident = False
        if cands:
            names = {c["姓名"] for c in cands}
            units = {c["校机构"] for c in cands}
            if len(cands) == 1 or "1.0" in cands[0]["方式"] \
                    or (len(names) == 1 and len(units) == 1):
                confident = True
        if not college:
            if confident:
                college = cands[0]["校机构"]
                basis = f"按第一作者={cands[0]['姓名']}在名单中的校机构"
            else:
                basis = "未能识别（需人工）"
                review_rows.append({
                    "记录ID": r["记录ID"], "类型": "学院未识别", "题名": r["题名"],
                    "原始值": str(r["第一作者单位"])[:80],
                    "候选": "；".join(f"{c['姓名']}({c['校机构']})" for c in cands[:4]),
                })
        cols["标注学院"].append(college if college else "待人工识别(见复核表)")
        cols["学院匹配依据"].append(basis)

        # --- 第一作者 ---
        if cands:
            best = cands[0]
            cols["第一作者中文"].append(best["姓名"])
            cols["第一作者拼音"].append(best["拼音"])
            cols["作者匹配状态"].append(best["方式"])
            # 仅当候选中文名不同（真正歧义）且学院未能从单位文本确定时提示复核
            names = {c["姓名"] for c in cands}
            if len(names) > 1 and "1.0" not in best["方式"] and "单位文本" not in basis:
                review_rows.append({
                    "记录ID": r["记录ID"], "类型": "第一作者多候选", "题名": r["题名"],
                    "原始值": r["第一作者"],
                    "候选": "；".join(f"{c['姓名']}({c['校机构']})" for c in cands[:4]),
                })
        else:
            raw = str(r["第一作者"])
            # 外单位作者：保留原名，拼音按原文转写
            if re.search(r"[一-鿿]", raw):
                cn = re.sub(r"[^\u4e00-\u9fff]", "", raw)
                cols["第一作者中文"].append(cn)
                cols["第一作者拼音"].append(" ".join(lazy_pinyin(cn)) if cn else "")
                cols["作者匹配状态"].append("中文名(未在名单/外单位)")
            else:
                cols["第一作者中文"].append("(外单位)")
                cols["第一作者拼音"].append(raw)
                cols["作者匹配状态"].append("外单位/未匹配")
        # --- 中科院分区（全部显式填写，不留空）---
        big = small = best_part = top = ""
        big_subj = small_subj = ""
        is_conf = str(r.get("文献类型", "")) == "CA"
        cas_hit = False
        if is_conf:
            big = small = best_part = top = big_subj = small_subj = "不适用-会议论文"
        elif cas_matcher is not None:
            hits = cas_matcher.match(str(r["刊名"]), str(r["ISSN"]), str(r["EISSN"]))
            if hits:
                cas_hit = True
                h = hits[0]["row"]
                big = norm_text(h.get("大类分区", "")) or "—"
                small = norm_text(h.get("小类分区最高", "")) or "—"
                best_part = norm_text(h.get("最高分区", "")) or "—"
                top = "是" if str(h.get("是否TOP", "")).strip().upper() == "Y" else "否"
                big_subj = norm_text(h.get("大类学科", "")) or "—"
                small_subj = norm_text(h.get("小类学科", "")) or "—"
                if hits[0]["匹配方式"] == "刊名模糊":
                    review_rows.append({
                        "记录ID": r["记录ID"], "类型": "刊名模糊匹配", "题名": r["题名"],
                        "原始值": r["刊名"],
                        "候选": f"{h.get('刊名','')} (相似度{hits[0]['相似度']})",
                    })
            else:
                big = small = best_part = top = big_subj = small_subj = "分区表未收录"
        else:
            big = small = best_part = top = big_subj = small_subj = "分区表未收录"
        cols["大类学科"].append(big_subj)
        cols["小类学科"].append(small_subj)
        cols["大类分区"].append(big)
        cols["小类分区"].append(small)
        cols["最高分区"].append(best_part)
        cols["是否TOP"].append(top)

    out = df.copy()
    for c, vals in cols.items():
        out[c] = vals
    review = pd.DataFrame(review_rows, columns=["记录ID", "类型", "题名", "原始值", "候选"])
    return out, review
