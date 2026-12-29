# -*- coding: utf-8 -*-
"""步骤6：期刊定级 —— 输出规定 14 列表头，全部单元格显式填写（无留空）。

口径原则：
1. 会议论文（CA）只评 CCF；期刊属性列一律标「不适用-会议论文」。
2. 期刊论文（JA/其他）评分区/卓越/高起点/北核；CCF 列标「不适用-非会议论文」。
3. 未命中/不适用/未收录一律写明原因，不允许空单元格。
4. 每条记录输出「定级依据说明」，记录各参照表的命中方式，可追溯。
"""
from __future__ import annotations

import re
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd

from .matching import JournalMatcher, squash
from .utils import norm_issn, norm_journal, norm_text

# 规定表头（与 输出产物规定表头.xlsx 一致）
GRADE_COLS = [
    "几区", "是否为TOP", "英文领军、梯队", "中文领军、梯队", "高起点新刊",
    "CCF会议评级", "北大核心排名", "所在类目北核总数", "北大核心占比",
    "北大核心前30%", "人文社科前30%", "北大核心前15%",
    "顶级期刊（TOP期刊、领军期刊）",
    "重要期刊（EI收录中文刊;2/3区期刊;梯队、高起点；北大核心前15%；人文社科类的期刊前30%",
]

NA_CONF = "不适用-会议论文"
NA_NONCONF = "不适用-非会议论文"
NA_FOREIGN = "不适用-外文期刊"
NO_HIT_ZONE = "未收录-中科院分区表无此刊"
NO_HIT_PKU = "未入北核目录"
NEED_REVIEW = "未匹配-需人工核对"
NOT_IN_LIST = "非入选"
NO_HIT_CCF = "未收录-不在CCF目录"

# 填表说明（写入产物 sheet，解释所有取值）
LEGEND = [
    ("几区", "1区/2区/3区/4区", "中科院升级版大类/小类取最高分区"),
    ("几区", NA_CONF, "会议论文不做期刊分区"),
    ("几区", NO_HIT_ZONE, "期刊论文但分区表未收录（如纯 EI 刊、中文核心刊）"),
    ("几区", NEED_REVIEW, "应可命中但未命中（如 SCI 刊名异常），见待人工复核"),
    ("是否为TOP", "是/否", "分区命中时按分区表 Top 标记；未命中时与几区同原因"),
    ("英文领军、梯队", "领军/梯队/非入选", "卓越计划英文期刊项目；非入选=该刊未列入卓越计划"),
    ("中文领军、梯队", "领军/梯队/非入选", "卓越计划中文期刊项目；非入选=该刊未列入卓越计划"),
    ("英文/中文领军、梯队", NA_CONF, "会议论文不做卓越计划评定"),
    ("高起点新刊", "是/否", "是否列入卓越计划高起点新刊项目"),
    ("CCF会议评级", "A/B/C", "会议简称（词边界）或全称命中 CCF 推荐目录"),
    ("CCF会议评级", NA_NONCONF, "期刊论文不做 CCF 会议评级"),
    ("CCF会议评级", NO_HIT_CCF, "会议论文但不在 CCF 推荐目录（普通会议属正常情况）"),
    ("CCF会议评级", NEED_REVIEW, "会议名缺失或无法提取简称，需人工核对"),
    ("北大核心排名/总数/占比", "正整数/百分比", "刊名命中北大核心（含经 EI 中文刊译名间接命中）"),
    ("北大核心排名/总数/占比", NO_HIT_PKU, "中文期刊但不在 2023 版北大核心目录"),
    ("北大核心排名/总数/占比", NA_FOREIGN, "外文期刊不做北核评定"),
    ("北大核心排名/总数/占比", NA_CONF, "会议论文不做北核评定"),
    ("北大核心排名/总数/占比", NEED_REVIEW, "中文期刊但刊名未能可靠匹配，见待人工复核"),
    ("北大核心前30%/前15%", "是/否", "前30%=排名/总数≤30% 或第1名；前15%=≤15% 或（第1名且总数≤6）"),
    ("人文社科前30%", "是/否", "仅人文社科类目（A/B/C/D/F/G/H/I/J/K）给出判定"),
    ("人文社科前30%", "不适用-非人文社科类目", "北核命中但类目为自然科学/工农业医药"),
    ("人文社科前30%", "不适用-非北核刊", "未命中北核，无类目可判"),
    ("顶级期刊", "是/否", "是 = 中科院TOP 或 英文/中文领军（逐行判定，无空值）"),
    ("重要期刊", "是/否", "是 = EI收录中文刊 或 2/3区 或 梯队/高起点 或 北核前15% 或 人文社科前30%"),
    ("定级依据说明", "文本", "各参照表的命中方式与对象，如「北核:经EI中文刊《航空学报》刊名精确命中」"),
]


def _load_ref(path, name_cols, issn_cols=None, threshold=0.9):
    p = Path(path)
    if not p.exists():
        return None
    df = pd.read_excel(str(p), engine="openpyxl", dtype=str)
    return JournalMatcher(df, name_cols=name_cols, issn_cols=issn_cols or [], threshold=threshold)


def _has_cjk(s: str) -> bool:
    return bool(re.search(r"[一-鿿]", s))


class Grader:
    def __init__(self, data_ref_dir, fuzzy_threshold: float = 0.9, reviewed_cas: bool = False):
        self.reviewed_cas = reviewed_cas
        d = Path(data_ref_dir)
        self.fuzzy = fuzzy_threshold
        self.pkucore = _load_ref(d / "pkucore_journals.xlsx", ["刊名"])
        self.cas = _load_ref(d / "cas_partition.xlsx", ["刊名", "刊名规范"],
                             ["ISSN规范", "EISSN规范"], threshold=0.92)
        self.excellence = _load_ref(d / "excellence_journals.xlsx",
                                    ["中文刊名", "英文刊名"], threshold=0.92)
        self.ei_cn = _load_ref(d / "ei_chinese_journals.xlsx",
                               ["中文刊名", "英文刊名", "刊名拼音"],
                               ["印刷版ISSN", "网络版ISSN"], threshold=0.92)
        ccf_path = d / "ccf_catalog.xlsx"
        ccf = pd.read_excel(str(ccf_path), engine="openpyxl", dtype=str) if ccf_path.exists() else pd.DataFrame()
        self.ccf = ccf
        # CCF 匹配索引：简称（词边界）与全称（紧凑全等/高相似）
        self._ccf_acronym: dict[str, list] = {}
        self._ccf_fullname: dict[str, list] = {}
        if len(ccf):
            for _, r in ccf.iterrows():
                short = norm_text(r.get("简称", "")).lower().strip("-")
                full = squash(str(r.get("全称", "")))
                if len(short) >= 3:
                    self._ccf_acronym.setdefault(short, []).append(r)
                if len(full) >= 10:
                    self._ccf_fullname.setdefault(full, []).append(r)

    # ---------------- 严格匹配 ----------------

    def _ei_cn_hit(self, name: str, issn: str, eissn: str):
        """EI 中文刊：ISSN 全等 / 规范名全等 / 长前缀（≥8字符）。禁止宽泛模糊。"""
        if self.ei_cn is None:
            return None
        for v in (norm_issn(issn), norm_issn(eissn)):
            if v and v in self.ei_cn.by_issn:
                return self.ei_cn.by_issn[v][0], "ISSN"
        n = norm_journal(name)
        if not n:
            return None
        if n in self.ei_cn.by_norm:
            return self.ei_cn.by_norm[n][0], "刊名精确"
        best = None
        for k, idxs in self.ei_cn.by_norm.items():
            # 记录刊名以参照刊名开头（'Hangkong Xuebao/Acta …' → 'Hangkong Xuebao'）
            if len(k) >= 8 and n.startswith(k):
                return idxs[0], "刊名前缀"
            if len(n) >= 12 and len(k) >= 12:
                r = SequenceMatcher(None, n, k).ratio()
                if r >= 0.9 and (best is None or r > best[0]):
                    best = (r, idxs[0], "刊名近似")
        if best:
            return best[1], f"{best[2]}{best[0]:.2f}"
        return None

    def _excellence_hits(self, name_cn: str, name_en: str, abbrev: str):
        """卓越计划：中/英文刊名精确或高相似（≥0.92，同文种）。禁止跨文种子串匹配。"""
        if self.excellence is None:
            return []
        out = []
        seen = set()

        def _try(nm: str):
            if not nm:
                return
            n = norm_journal(nm)
            if not n or n in seen:
                return
            seen.add(n)
            if n in self.excellence.by_norm:
                for i in self.excellence.by_norm[n]:
                    out.append((i, "精确"))
                return
            for k, idxs in self.excellence.by_norm.items():
                if not k or _has_cjk(k) != _has_cjk(n):
                    continue
                r = SequenceMatcher(None, n, k).ratio()
                if r >= 0.92:
                    for i in idxs:
                        out.append((i, f"相似{r:.2f}"))

        _try(name_en)
        _try(name_cn)
        _try(abbrev)
        return out

    def _ccf_grade(self, conf_name: str, source_name: str) -> tuple[str, str]:
        """CCF：仅会议缩写词（全大写/含数字/驼峰，或出现在末尾/括号位置）或全称精确匹配。

        普通英文单词（Image/Networks/Concurrent 等）不作为缩写候选，杜绝子串误命中。
        """
        text = norm_text(conf_name) or norm_text(source_name)
        if not text:
            return NEED_REVIEW, "会议名缺失"
        sq = squash(text)
        # 候选缩写：①全大写 3+ ②含数字的字母数字串 ③驼峰（内部大写）④末尾逗号段 ⑤括号内
        cands: set[str] = set()
        for t in re.findall(r"\b[A-Z][A-Z0-9\-]{2,12}\b", text):          # 全大写
            cands.add(t.lower().strip("-"))
        for t in re.findall(r"\b[A-Za-z][A-Za-z0-9\-]*\d[A-Za-z0-9\-]*\b", text):  # 含数字
            cands.add(t.lower().strip("-"))
        for t in re.findall(r"\b[A-Z][a-z]+[A-Z][A-Za-z0-9\-]*\b", text):  # 驼峰 CENet/SecureComm
            cands.add(t.lower().strip("-"))
        # 末尾逗号段：去年份后若为单一词则整词收作缩写（EI 命名惯例 '…, ACRONYM 2025'）；
        # 多词时仅收全大写/含数字/驼峰词
        tail = re.split(r"[,，]", text)[-1].strip("()（） ")
        tail = re.sub(r"\b(19|20)\d{2}\b", " ", tail).strip()
        tail_tokens = re.findall(r"[A-Za-z][A-Za-z0-9\-]{2,12}", tail)
        if len(tail_tokens) == 1:
            cands.add(tail_tokens[0].lower().strip("-"))
        else:
            for t in tail_tokens:
                if re.fullmatch(r"[A-Z][A-Z0-9\-]{2,12}", t) or any(ch.isdigit() for ch in t) \
                        or re.fullmatch(r"[A-Z][a-z]+[A-Z][A-Za-z0-9\-]*", t):
                    cands.add(t.lower().strip("-"))
        for grp in re.findall(r"[（(]([^）)]{2,24})[）)]", text):          # 括号内
            for t in re.findall(r"[A-Za-z][A-Za-z0-9\-]{2,12}", grp):
                cands.add(t.lower().strip("-"))
        best = None
        for c in cands:
            for row in self._ccf_acronym.get(c, []):
                g = str(row["等级"])
                if best is None or g < best[0]:
                    best = (g, f"简称{norm_text(row['简称'])}命中")
        if best:
            return best[0], best[1]
        for k, rows in self._ccf_fullname.items():
            if k == sq:
                return str(rows[0]["等级"]), "全称精确命中"
            if abs(len(k) - len(sq)) <= 4:
                r = SequenceMatcher(None, k, sq).ratio()
                if r >= 0.95:
                    return str(rows[0]["等级"]), f"全称相似{r:.2f}命中"
        return NO_HIT_CCF, "不在CCF目录"

    # ---------------- 单条定级 ----------------

    def grade_one(self, row) -> dict:
        name = norm_text(row.get("刊名", ""))
        abbrev = norm_text(row.get("刊名简称", ""))
        issn = norm_text(row.get("ISSN", ""))
        eissn = norm_text(row.get("EISSN", ""))
        doc = str(row.get("文献类型", "") or "")
        is_conf = doc == "CA"
        out = {c: "" for c in GRADE_COLS}
        evid: list[str] = []
        ei_cn_flag = "否"
        is_chinese = False

        # ========== 会议论文：只评 CCF ==========
        if is_conf:
            for c in ("几区", "是否为TOP", "英文领军、梯队", "中文领军、梯队",
                      "高起点新刊", "北大核心排名", "所在类目北核总数", "北大核心占比",
                      "北大核心前30%", "人文社科前30%", "北大核心前15%"):
                out[c] = NA_CONF
            g, why = self._ccf_grade(str(row.get("会议名称", "")), name)
            out["CCF会议评级"] = g
            evid.append(f"CCF:{why}")
        else:
            out["CCF会议评级"] = NA_NONCONF
            evid.append("CCF:非会议论文不评定")

            # ---- EI 收录中文刊（并获得中文刊名线索）----
            cn_title = ""
            ei_hit = self._ei_cn_hit(name, issn, eissn)
            if ei_hit:
                idx, how = ei_hit
                cn_title = norm_text(self.ei_cn.records[idx].get("中文刊名", ""))
                ei_cn_flag = "是"
                evid.append(f"EI中文刊:{how}《{cn_title}》")

            is_chinese = _has_cjk(name) or bool(cn_title)

            # ---- 中科院分区 ----
            cas_hit = None
            if self.cas is not None:
                hits = self.cas.match(name, issn, eissn)
                if hits:
                    cas_hit = hits[0]
            if cas_hit:
                h = cas_hit["row"]
                best = norm_text(h.get("最高分区", ""))
                out["几区"] = f"{best}区" if best else NO_HIT_ZONE
                out["是否为TOP"] = "是" if str(h.get("是否TOP", "")).upper() == "Y" else "否"
                evid.append(f"分区:{cas_hit['匹配方式']}《{h.get('刊名','')}》大类{h.get('大类分区','')}/小类{h.get('小类分区最高','')}")
            else:
                if str(row.get("来源库", "")) == "SCI":
                    out["几区"] = NEED_REVIEW
                    out["是否为TOP"] = NEED_REVIEW
                    evid.append("分区:SCI刊未命中分区表(需人工)")
                else:
                    out["几区"] = NO_HIT_ZONE
                    out["是否为TOP"] = NO_HIT_ZONE
                    evid.append("分区:分区表未收录(非SCIE刊)")

            # ---- 卓越计划 / 高起点新刊 ----
            eng = cn = NOT_IN_LIST
            hq = "否"
            ex_hits = self._excellence_hits(cn_title if is_chinese else "", name, abbrev)
            for i, how in ex_hits:
                rr = self.excellence.records[i]
                tier = str(rr.get("层级", ""))
                lang = str(rr.get("语种", ""))
                label = norm_text(rr.get("中文刊名", "")) or norm_text(rr.get("英文刊名", ""))
                evid.append(f"卓越计划:{how}《{label}》{lang}{tier}")
                if tier == "高起点新刊":
                    hq = "是"
                elif tier in ("领军", "梯队"):
                    if lang == "英文":
                        if eng == NOT_IN_LIST or tier == "领军":
                            eng = tier
                    else:
                        if cn == NOT_IN_LIST or tier == "领军":
                            cn = tier
            if not ex_hits:
                evid.append("卓越计划:未入选")
            out["英文领军、梯队"] = eng
            out["中文领军、梯队"] = cn
            out["高起点新刊"] = hq

            # ---- 北大核心 ----
            pku_keys = ("北大核心排名", "所在类目北核总数", "北大核心占比",
                        "北大核心前30%", "人文社科前30%", "北大核心前15%")
            if not is_chinese:
                for c in pku_keys:
                    out[c] = NA_FOREIGN
                evid.append("北核:外文期刊不评定")
            else:
                pku_hit = None
                how = ""
                if self.pkucore is not None:
                    probe_cn = name if _has_cjk(name) else ""
                    hits = self.pkucore.match(probe_cn) if probe_cn else []
                    if hits:
                        how = f"刊名精确命中《{hits[0]['row'].get('刊名','')}》"
                    if not hits and cn_title:
                        hits = self.pkucore.match(cn_title)
                        if hits:
                            how = f"经EI中文刊《{cn_title}》精确命中《{hits[0]['row'].get('刊名','')}》"
                    if hits:
                        pku_hit = hits[0]
                if pku_hit:
                    h = pku_hit["row"]
                    rank = int(h.get("排名", 0) or 0)
                    total = int(h.get("所在类目北核总数", 0) or 0)
                    out["北大核心排名"] = str(rank)
                    out["所在类目北核总数"] = str(total)
                    pct = rank / total if total else 0.0
                    out["北大核心占比"] = f"{pct:.1%}" if total else "—"
                    top30 = pct <= 0.30 or rank == 1
                    top15 = (pct <= 0.15) or (rank == 1 and total <= 6)
                    out["北大核心前30%"] = "是" if top30 else "否"
                    out["北大核心前15%"] = "是" if top15 else "否"
                    if str(h.get("人文社科类目", "")).upper() == "Y":
                        out["人文社科前30%"] = "是" if top30 else "否"
                    else:
                        out["人文社科前30%"] = "不适用-非人文社科类目"
                    evid.append(f"北核:{how}·类目《{h.get('类目','')}》{rank}/{total}")
                else:
                    probe = name if _has_cjk(name) else cn_title
                    reason = NO_HIT_PKU if probe else NEED_REVIEW
                    for c in pku_keys:
                        out[c] = reason
                    if reason == NO_HIT_PKU:
                        evid.append(f"北核:未入北核目录(刊名={probe})")
                    else:
                        evid.append("北核:无可靠中文刊名可匹配(需人工)")

        # 分步模式以05b已确认字段为准，避免重新匹配覆盖人工分区/TOP修订。
        if self.reviewed_cas and not is_conf:
            zone = norm_text(row.get("最高分区", ""))
            top = norm_text(row.get("是否TOP", ""))
            out["几区"] = f"{zone}区" if zone in ("1", "2", "3", "4") else (
                NO_HIT_ZONE if zone == "分区表未收录" else (zone or NEED_REVIEW))
            out["是否为TOP"] = top if top in ("是", "否") else (
                NO_HIT_ZONE if top == "分区表未收录" else (top or NEED_REVIEW))
            evid = [item for item in evid if not item.startswith("分区:")]
            evid.append(f"分区:沿用05b人工确认（最高分区={zone}，TOP={top}）")

        # ---- 派生：顶级 / 重要（恒有判定）----
        is_top = (out["是否为TOP"] == "是" or out["英文领军、梯队"] == "领军"
                  or out["中文领军、梯队"] == "领军")
        out["顶级期刊（TOP期刊、领军期刊）"] = "是" if is_top else "否"

        zone23 = out["几区"] in ("2区", "3区")
        tier_any = (out["英文领军、梯队"] == "梯队" or out["中文领军、梯队"] == "梯队"
                    or out["高起点新刊"] == "是")
        imp = (not is_conf) and (
            (is_chinese and ei_cn_flag == "是") or zone23 or tier_any
            or out["北大核心前15%"] == "是" or out["人文社科前30%"] == "是")
        out["重要期刊（EI收录中文刊;2/3区期刊;梯队、高起点；北大核心前15%；人文社科类的期刊前30%"] = "是" if imp else "否"
        out["定级依据说明"] = "；".join(evid)
        return out


def apply_grading(df: pd.DataFrame, grader: Grader) -> pd.DataFrame:
    grades = [grader.grade_one(r) for _, r in df.iterrows()]
    gdf = pd.DataFrame(grades, columns=GRADE_COLS + ["定级依据说明"])
    return pd.concat([df.reset_index(drop=True), gdf], axis=1)
