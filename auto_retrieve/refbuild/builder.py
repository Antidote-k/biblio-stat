# -*- coding: utf-8 -*-
"""参照表构建编排：解析 分类标准参照/ 下原始件 → 结构化 xlsx。

输入文件（在 source_dir 中按文件名关键字定位，可改名但需含关键字）：
  - 2023北大核心_OCR.pdf            → pkucore_journals.xlsx
  - CCF…目录.pdf                    → ccf_catalog.xlsx
  - 中国科技期刊卓越行动计划….docx    → excellence_journals.xlsx
  - …高起点新刊….doc（可选）          → 并入 excellence_journals.xlsx
  - 中科院分区升级版….xlsx           → cas_partition.xlsx
  - …ei收录中文刊….xlsx             → ei_chinese_journals.xlsx
"""
from __future__ import annotations

from pathlib import Path

from .ccf import parse_ccf
from .excellence import parse_excellence
from .pkucore import parse_pkucore, validate
from .sources import build_cas, build_ei_chinese

# (输出文件名, 源文件名关键字, 处理器)
_JOBS = [
    ("pkucore_journals.xlsx", ["北大核心"], "pkucore"),
    ("ccf_catalog.xlsx", ["CCF"], "ccf"),
    ("excellence_journals.xlsx", ["卓越行动计划"], "excellence"),
    ("cas_partition.xlsx", ["中科院分区"], "cas"),
    ("ei_chinese_journals.xlsx", ["ei收录中文刊", "EI收录中文刊", "CHINESE"], "ei_cn"),
]


def _find(source_dir: Path, keys: list[str], suffixes: tuple[str, ...] | None = None) -> Path | None:
    for p in sorted(Path(source_dir).iterdir()):
        if not p.is_file() or p.name.startswith("~"):
            continue
        if suffixes and p.suffix.lower() not in suffixes:
            continue
        low = p.name.lower()
        if any(k.lower() in low for k in keys):
            return p
    return None


def build_reference_tables(source_dir: Path, out_dir: Path) -> list[str]:
    """构建全部参照表，返回逐条日志。"""
    source_dir, out_dir = Path(source_dir), Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    log: list[str] = []
    files = {kind: _find(source_dir, keys,
                         suffixes=(".docx",) if kind == "excellence" else None)
             for _, keys, kind in _JOBS}

    for out_name, keys, kind in _JOBS:
        src = files.get(kind)
        if src is None:
            log.append(f"[缺失] 未找到 {out_name} 的源文件（关键字 {keys}），跳过")
            continue
        try:
            if kind == "pkucore":
                df, expected = parse_pkucore(src)
                issues, _ = validate(df, expected)
                log.append(f"[构建] {out_name}: {len(df)} 条 / {df['类目'].nunique()} 类，"
                           f"校验提示 {len(issues)} 条")
                for i in issues[:5]:
                    log.append(f"        {i}")
            elif kind == "ccf":
                df = parse_ccf(src)
                n_ab = len(df[(df["类别"] == "会议") & (df["等级"].isin(["A", "B"]))])
                log.append(f"[构建] {out_name}: {len(df)} 条（会议 A/B 类 {n_ab}）")
            elif kind == "excellence":
                doc = _find(source_dir, ["高起点新刊"], suffixes=(".doc",))
                df = parse_excellence(src, doc)
                log.append(f"[构建] {out_name}: {len(df)} 条"
                           + (f"（含高起点新刊附件 {doc.name}）" if doc else ""))
            elif kind == "cas":
                df = build_cas(src)
                log.append(f"[构建] {out_name}: {len(df)} 条"
                           f"（TOP {int((df['是否TOP'] == 'Y').sum())}）")
            elif kind == "ei_cn":
                df = build_ei_chinese(src)
                log.append(f"[构建] {out_name}: {len(df)} 条")
            else:
                continue
            df.to_excel(out_dir / out_name, index=False)
        except Exception as e:  # noqa: BLE001
            log.append(f"[错误] {out_name} 构建失败（源 {src.name}）: {e}")
    return log
