# -*- coding: utf-8 -*-
"""步骤1：汇总原始数据 —— 读取各库导出文件并统一为标准字段。"""
from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

from .utils import norm_doi, norm_issn, norm_text, smart_read_excel

UNIFIED_COLS = [
    "记录ID", "来源库", "题名", "作者", "作者列表", "第一作者", "第一作者全名",
    "第一作者单位", "全部单位", "通讯作者", "刊名", "刊名简称", "文献类型",
    "文献类型说明", "发表时间", "发表时间精度", "发表时间原值", "补充时间",
    "年份", "卷", "期", "页码", "DOI", "ISSN", "EISSN", "语言", "关键词",
    "摘要", "学科原值", "基金", "被引次数", "高被引", "热点论文", "会议名称",
    "唯一标识", "导出日期", "文件来源", "原始行号",
]


def _empty_record() -> dict:
    return {c: "" for c in UNIFIED_COLS}


def _split_authors(s: str) -> list[str]:
    return [a.strip() for a in re.split(r"[;；]", norm_text(s)) if a.strip()]


def _sci_first_affil(addresses: str, first_author: str) -> str:
    """Addresses 形如 [Name1] addr1; [Name2] addr2。取第一作者第一个地址块。"""
    txt = norm_text(addresses)
    if not txt:
        return ""
    blocks = re.split(r";(?=\s*\[)", txt)
    first_name_key = re.sub(r"[.\-\s]+", "", first_author.split(",")[0].lower())
    for b in blocks:
        m = re.match(r"\[([^\]]+)\]\s*(.*)", b.strip())
        if not m:
            continue
        who = re.sub(r"[.\-\s]+", "", m.group(1).lower())
        if first_name_key and first_name_key in who:
            return m.group(2).strip()
    # 兜底：第一块
    m = re.match(r"\[([^\]]+)\]\s*(.*)", blocks[0].strip())
    return m.group(2).strip() if m else blocks[0].strip()


def _ei_first_affil(author: str, affiliations: str) -> str:
    """EI: Author 'A (1); B (2) (1)'，Author affiliation '(1) addr1 (2) addr2'。"""
    first = _split_authors(author)[:1]
    first = first[0] if first else ""
    nums = re.findall(r"\((\d+)\)", first)
    aff = norm_text(affiliations)
    blocks: dict[str, str] = {}
    for m in re.finditer(r"\((\d+)\)\s*(.*?)(?=\(\d+\)|$)", aff):
        blocks[m.group(1)] = m.group(2).strip().rstrip("; ")
    if nums:
        return blocks.get(nums[0], "")
    return next(iter(blocks.values()), "") if blocks else ""


def ingest_sci(path: Path, df=None) -> pd.DataFrame:
    df = smart_read_excel(path) if df is None else df
    rows = []
    for i, r in df.iterrows():
        rec = _empty_record()
        authors = norm_text(r.get("Authors", ""))
        alist = _split_authors(authors)
        first = alist[0] if alist else ""
        full_names = norm_text(r.get("Author Full Names", ""))
        first_full = _split_authors(full_names)[0] if _split_authors(full_names) else ""
        rec.update({
            "来源库": "SCI", "题名": norm_text(r.get("Article Title")),
            "作者": authors, "作者列表": "；".join(alist), "第一作者": first,
            "第一作者全名": first_full,
            "第一作者单位": _sci_first_affil(str(r.get("Addresses", "")), first_full or first),
            "全部单位": norm_text(r.get("Addresses", "")),
            "通讯作者": norm_text(r.get("Reprint Addresses", "")),
            "刊名": norm_text(r.get("Source Title")),
            "刊名简称": norm_text(r.get("Journal Abbreviation")),
            "文献类型": "JA" if str(r.get("Publication Type", "")).strip() == "J" else "其他",
            "文献类型说明": norm_text(r.get("Document Type")),
            "发表时间原值": norm_text(r.get("Publication Date")),
            "补充时间": norm_text(r.get("Early Access Date")),
            "年份": norm_text(r.get("Publication Year")),
            "卷": norm_text(r.get("Volume")), "期": norm_text(r.get("Issue")),
            "页码": norm_text(r.get("Start Page")) + "-" + norm_text(r.get("End Page"))
                    if norm_text(r.get("End Page")) else norm_text(r.get("Start Page")),
            "DOI": norm_doi(r.get("DOI")), "ISSN": norm_issn(r.get("ISSN")),
            "EISSN": norm_issn(r.get("eISSN")), "语言": norm_text(r.get("Language")),
            "关键词": norm_text(r.get("Author Keywords")),
            "摘要": norm_text(r.get("Abstract")),
            "学科原值": norm_text(r.get("WoS Categories")) or norm_text(r.get("Research Areas")),
            "基金": norm_text(r.get("Funding Orgs")),
            "被引次数": norm_text(r.get("Times Cited, WoS Core")),
            "高被引": norm_text(r.get("Highly Cited Status")),
            "热点论文": norm_text(r.get("Hot Paper Status")),
            "唯一标识": norm_text(r.get("UT (Unique WOS ID)")),
            "导出日期": norm_text(r.get("Date of Export")),
            "文件来源": Path(path).name, "原始行号": str(i + 2),
        })
        rows.append(rec)
    return pd.DataFrame(rows)


def ingest_ei(path: Path, df=None) -> pd.DataFrame:
    df = smart_read_excel(path) if df is None else df
    rows = []
    for i, r in df.iterrows():
        rec = _empty_record()
        authors = norm_text(r.get("Author", ""))
        alist = _split_authors(authors)
        first = alist[0] if alist else ""
        dt = norm_text(r.get("Document type"))
        doc_cls = "JA" if "Journal article" in dt else ("CA" if "Conference" in dt else "其他")
        rec.update({
            "来源库": "EI", "题名": norm_text(r.get("Title")),
            "作者": authors, "作者列表": "；".join(alist), "第一作者": first,
            "第一作者全名": first,
            "第一作者单位": _ei_first_affil(authors, str(r.get("Author affiliation", ""))),
            "全部单位": norm_text(r.get("Author affiliation")),
            "通讯作者": norm_text(r.get("Corresponding author(s)")),
            "刊名": norm_text(r.get("Source")) or norm_text(r.get("Conference name")),
            "刊名简称": norm_text(r.get("Abbreviated source title")),
            "文献类型": doc_cls, "文献类型说明": dt,
            "发表时间原值": norm_text(r.get("Issue date")),
            "年份": norm_text(r.get("Publication year")),
            "卷": norm_text(r.get("Volume")), "期": norm_text(r.get("Issue")),
            "页码": norm_text(r.get("Pages")),
            "DOI": norm_doi(r.get("DOI")), "ISSN": norm_issn(r.get("ISSN")),
            "EISSN": norm_issn(r.get("E-ISSN")), "语言": norm_text(r.get("Language")),
            "关键词": norm_text(r.get("Uncontrolled terms")) or norm_text(r.get("Controlled/Subject terms")),
            "摘要": norm_text(r.get("Abstract")),
            "学科原值": norm_text(r.get("Main heading")) or norm_text(r.get("Classification code")),
            "基金": norm_text(r.get("Funding text")),
            "会议名称": norm_text(r.get("Conference name")),
            "唯一标识": norm_text(r.get("Accession number")),
            "文件来源": Path(path).name, "原始行号": str(i + 2),
        })
        rows.append(rec)
    return pd.DataFrame(rows)


def ingest_cnki(path: Path, df=None) -> pd.DataFrame:
    df = smart_read_excel(path) if df is None else df
    # 兼容列名带后缀（Title-题名）的情况
    def col(r, *keys):
        for k in r.index:
            for want in keys:
                if str(k).startswith(want):
                    return r[k]
        return ""

    rows = []
    for i, r in df.iterrows():
        rec = _empty_record()
        authors = norm_text(col(r, "Author-作者", "作者"))
        alist = _split_authors(authors)
        first_duty = norm_text(col(r, "FirstDuty", "第一责任"))
        first = first_duty or (alist[0] if alist else "")
        organ = norm_text(col(r, "Organ-单位", "单位"))
        organs = [o.strip() for o in re.split(r"[;；]", organ) if o.strip()]
        rec.update({
            "来源库": "CNKI", "题名": norm_text(col(r, "Title-题名", "题名")),
            "作者": authors, "作者列表": "；".join(alist),
            "第一作者": first, "第一作者全名": first,
            "第一作者单位": organs[0] if organs else "",
            "全部单位": organ, "通讯作者": "",
            "刊名": norm_text(col(r, "Source-文献来源", "文献来源")),
            "文献类型": "JA", "文献类型说明": "期刊",
            "发表时间原值": norm_text(col(r, "PubTime", "发表时间")),
            "年份": norm_text(col(r, "Year-年", "年")),
            "卷": norm_text(col(r, "Volume-卷", "卷")),
            "期": norm_text(col(r, "Period-期", "期")),
            "页码": norm_text(col(r, "PageCount", "页码")),
            "DOI": norm_doi(col(r, "DOI")),
            "ISSN": norm_issn(col(r, "ISSN", "国际标准刊号")),
            "语言": "中文",
            "关键词": norm_text(col(r, "Keyword-关键词", "关键词")),
            "摘要": norm_text(col(r, "Summary-摘要", "摘要")),
            "学科原值": norm_text(col(r, "CLC", "中图分类号")),
            "基金": norm_text(col(r, "Fund-基金", "基金")),
            "唯一标识": norm_text(col(r, "DOI")) or norm_text(col(r, "URL", "网址")),
            "文件来源": Path(path).name, "原始行号": str(i + 2),
        })
        rows.append(rec)
    return pd.DataFrame(rows)


def ingest_generic(path: Path, source_name: str) -> pd.DataFrame:
    """CPCI/SSCI 等外部提供表格：按常见 WoS 导出列名尽力映射。"""
    df = smart_read_excel(path)
    frames = []
    for i, r in df.iterrows():
        rec = _empty_record()
        authors = norm_text(r.get("Authors", r.get("Author", "")))
        alist = _split_authors(authors)
        first = alist[0] if alist else ""
        title = norm_text(r.get("Article Title", r.get("Title", r.get("题名", ""))))
        if not title:
            continue
        rec.update({
            "来源库": source_name, "题名": title,
            "作者": authors, "作者列表": "；".join(alist),
            "第一作者": first, "第一作者全名": first,
            "第一作者单位": _sci_first_affil(str(r.get("Addresses", r.get("Author affiliation", ""))), first),
            "全部单位": norm_text(r.get("Addresses", r.get("Author affiliation", ""))),
            "刊名": norm_text(r.get("Source Title", r.get("Source", r.get("文献来源", "")))),
            "文献类型": "JA" if "J" in str(r.get("Publication Type", "J")) else "其他",
            "文献类型说明": norm_text(r.get("Document Type", r.get("Document type", ""))),
            "发表时间原值": norm_text(r.get("Publication Date", r.get("Issue date", r.get("发表时间", "")))),
            "年份": norm_text(r.get("Publication Year", r.get("Publication year", r.get("Year", "")))),
            "DOI": norm_doi(r.get("DOI")),
            "ISSN": norm_issn(r.get("ISSN")), "EISSN": norm_issn(r.get("eISSN", r.get("E-ISSN"))),
            "摘要": norm_text(r.get("Abstract", r.get("摘要", ""))),
            "学科原值": norm_text(r.get("WoS Categories", r.get("Research Areas", ""))),
            "会议名称": norm_text(r.get("Conference Title", r.get("Conference name", ""))),
            "唯一标识": norm_text(r.get("UT (Unique WOS ID)", r.get("Accession number", ""))),
            "文件来源": Path(path).name, "原始行号": str(i + 2),
        })
        frames.append(rec)
    return pd.DataFrame(frames)


def detect_source(path: Path) -> str | None:
    """兼容调用，只有来源唯一时才返回该来源。"""
    from .intake import raw_kind, source_series
    df = smart_read_excel(path)
    kind = raw_kind(df.columns)
    if kind == "WoS":
        values = set(source_series(df,path))
        return next(iter(values)) if len(values)==1 and "" not in values else None
    return kind or None


def ingest_all(lit_dir: Path, selected=None, options=None) -> tuple[pd.DataFrame, list[str]]:
    """读取文献库目录下全部表格，返回统一数据框与处理日志。"""
    logs = []
    frames = []
    files = list(selected) if selected is not None else sorted([p for p in Path(lit_dir).iterdir()
                    if p.suffix.lower() in (".xls", ".xlsx", ".csv") and not p.name.startswith("~")])
    for p in files:
        from .intake import raw_kind, source_series, WOS
        try:
            option = (options or {}).get(str(Path(p).resolve()), {})
            raw = smart_read_excel(p,sheet=option.get("sheet",0)).fillna("")
            raw.columns = [str(c).strip() for c in raw.columns]
            kind = raw_kind(raw.columns)
            if raw.empty:
                raise ValueError("工作表没有数据行")
            if kind == "WoS":
                fallback = option.get("fallback","")
                if fallback and fallback not in WOS:
                    raise ValueError("请选择 SCI、SSCI 或 CPCI")
                sources = source_series(raw,p,fallback)
                if sources.eq("").any():
                    raise ValueError("部分行缺少索引，请在“核对输入”中选择 SCI、SSCI 或 CPCI")
                df = ingest_sci(p, raw)
                df["来源库"] = list(sources)
            elif kind == "EI":
                df = ingest_ei(p, raw)
            elif kind == "CNKI":
                df = ingest_cnki(p, raw)
            else:
                raise ValueError("表头不属于支持的原始数据库导出，请核对工作表")
            if df.empty or not df["题名"].astype(str).str.strip().ne("").any():
                raise ValueError("未找到有效题名，请检查所选工作表")
            logs.append(f"[读取] {p.name} / {option.get('sheet','首张表')} → {df['来源库'].value_counts().to_dict()}")
            frames.append(df)
        except Exception as e:  # noqa: BLE001
            logs.append(f"[错误] {p.name} 读取失败: {e}")
    if not frames:
        return pd.DataFrame(columns=UNIFIED_COLS), logs
    out = pd.concat(frames, ignore_index=True)
    out = out[out["题名"].astype(str).str.len() > 0].copy()
    out["记录ID"] = [f"R{i:05d}" for i in range(1, len(out) + 1)]
    out = out[[c for c in UNIFIED_COLS]]
    return out.reset_index(drop=True), logs
