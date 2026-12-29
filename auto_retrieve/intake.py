"""按内容识别工程输入，汇报每张候选工作表的可用状态。"""
from dataclasses import dataclass
from pathlib import Path
import re
import unicodedata
import pandas as pd


WOS = ("SCI", "SSCI", "CPCI")
SOURCE_PENDING = "待指定索引"


def raw_kind(columns):
    cols = set(columns)
    if {"记录ID", "来源库"} <= cols:
        return ""
    if "Article Title" in cols:
        return "WoS"
    if "Title" in cols and ("Accession number" in cols or "Document type" in cols):
        return "EI"
    if any(c.startswith(("Title-题名", "题名")) for c in cols) and any(
            c.startswith(("作者", "Author-作者", "Organ-", "SrcDatabase", "文献来源", "单位")) for c in cols):
        return "CNKI"
    return ""


def index_of(value):
    s = str(value).upper()
    if re.search(r"\bSCI(?:-EXPANDED|E)?\b", s) or "SCIENCE CITATION INDEX EXPANDED" in s:
        return "SCI"
    if "SSCI" in s or "SOCIAL SCIENCE CITATION INDEX" in s or "SOCIAL SCIENCES CITATION INDEX" in s:
        return "SSCI"
    if "CPCI" in s or "CONFERENCE PROCEEDINGS CITATION INDEX" in s:
        return "CPCI"
    return ""


def name_hint(path):
    s = unicodedata.normalize("NFKC", Path(path).stem).upper()
    tokens = set(re.findall(r"(?<![A-Z])(?:SSCI|SCIE?|CPCI)(?![A-Z])", s))
    normalized = {"SCI" if x == "SCIE" else x for x in tokens}
    return normalized.pop() if len(normalized) == 1 else ""


def source_series(frame, path, fallback=""):
    # 以每行导出的索引为准。多重收录沿用工程保留优先级。
    col = "Web of Science Index"
    source = frame[col].map(index_of) if col in frame else pd.Series("",index=frame.index,dtype=str)
    return source.replace("", fallback or name_hint(path))


def input_files(folder):
    return sorted((p for p in Path(folder).iterdir() if p.is_file() and
                   p.suffix.lower() in (".xlsx", ".xls") and not p.name.startswith("~")),key=lambda p:p.name.casefold())


@dataclass
class Choice:
    path: Path
    sheet: str
    kind: str
    detail: str
    fallback: str = ""


def inspect_inputs(paths, step):
    from .excel_input import required_columns
    choices, problems = [], []
    for file in paths:
        p = Path(file).resolve()
        matches = []
        reasons = []
        try:
            with pd.ExcelFile(p,engine="calamine" if p.suffix.lower()==".xls" else "openpyxl") as book:
                for sheet in book.sheet_names:
                    head = book.parse(sheet,nrows=1,dtype=str,keep_default_na=False)
                    cols = [str(c).strip() for c in head.columns]
                    if not len(head):
                        reasons.append(f"{sheet} 没有数据行")
                        # 已确认的空明细可用于下游统计。
                        if step=="01": continue
                    if step!="01":
                        missing=[c for c in required_columns(step) if c not in cols]
                        if not missing:
                            matches.append(Choice(p,sheet,"明细","所需字段齐全"))
                        elif "记录ID" in cols:
                            reasons.append(f"{sheet} 缺少 " + "、".join(missing[:4]))
                        continue
                    kind=raw_kind(cols)
                    if kind not in ("WoS","EI","CNKI"):continue
                    if kind!="WoS":
                        matches.append(Choice(p,sheet,kind,"按导出字段识别"))
                        continue
                    fallback=name_hint(p)
                    has_index="Web of Science Index" in cols
                    unknown=True
                    if has_index:
                        ix=cols.index("Web of Science Index")
                        values=book.parse(sheet,usecols=[ix],dtype=str,keep_default_na=False).iloc[:,0]
                        unknown=values.map(index_of).eq("").any()
                    note="按每行索引归类（多重收录按 SCI、SSCI、CPCI 顺序）"
                    if unknown:
                        note="缺少可识别索引，请指定来源" if not fallback else f"无索引行依据文件名归为 {fallback}"
                    matches.append(Choice(p,sheet,"WoS",note,(fallback or SOURCE_PENDING) if unknown else ""))
        except Exception as exc:
            issue = "无读取权限或被占用，请关闭 Excel 后重试" if isinstance(exc,PermissionError) else "无法读取，请检查文件是否损坏、加密或扩展名与格式不符"
            problems.append(f"{p.name}：{issue}")
            continue
        if matches:choices.extend(matches)
        else:problems.append(f"{p.name}：" + ("；".join(reasons[:2]) or ("缺少支持的原始数据库表头" if step=="01" else "未找到本步骤需要的完整明细表")))
    return choices,problems
