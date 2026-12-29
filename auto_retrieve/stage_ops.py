"""单步计算。每一步只接收上一检查点已经核验的有效记录。"""
from __future__ import annotations

import pandas as pd

from .annotate import annotate, load_roster
from .filters import (_dedup_keys, _mark_dups, _cross_dup, clean_cols,
                      filter_affiliation, resolve_dates, SOURCE_PRIORITY)
from .grade import GRADE_COLS, LEGEND, Grader, apply_grading
from .ingest import ingest_all
from .matching import JournalMatcher
from .statistics import build_statistics
from .utils import parse_date_any

DECISION = "审核决定"
NOTE = "人工备注"
PERSON_COLS = ["标注学院", "学院匹配依据", "第一作者中文", "第一作者拼音", "作者匹配状态"]
CAS_COLS = ["大类学科", "小类学科", "大类分区", "小类分区", "最高分区", "是否TOP"]


def _within(df):
    d = _dedup_keys(df)
    d["_pri"] = d["来源库"].map(SOURCE_PRIORITY).fillna(9).astype(int)
    d = d.sort_values(["_pri", "记录ID"], kind="stable")
    dup = pd.Series(False, index=d.index, dtype=bool)
    for key in ("_doi", "_ty", "_title"):
        # 空题名不能仅因年份相同而被合并。
        hit = _mark_dups(d, [key])
        if key == "_ty":
            hit &= d["_title"].ne("")
        dup |= hit
    return d.loc[~dup]


def _review(full, kept_ids, reason):
    full = clean_cols(full).copy()
    full[DECISION] = full["记录ID"].isin(set(kept_ids)).map({True: "保留", False: "剔除"})
    full["本步建议依据"] = reason
    full[NOTE] = ""
    return full


def compute(step, df, cfg, raw_files=None, raw_options=None):
    """返回 (核验主表, 只读辅助表)。"""
    extras = {}
    if step == "01":
        full, logs = ingest_all(cfg.literature_dir, raw_files, raw_options)
        if any(line.startswith("[错误]") or line.startswith("[跳过]") for line in logs):
            raise ValueError("原始文件未完整导入，请先处理后重试：\n" + "\n".join(logs))
        if full.empty:
            raise ValueError("未读取到文献数据，请检查文献库目录和文件格式。")
        extras["导入日志"] = pd.DataFrame({"日志": logs})
        return _review(full, full["记录ID"], "核对导入数量、题名、来源、单位和日期原值"), extras

    full = df.copy()
    kept_ids = full["记录ID"]
    reason = "请核验本步输出"
    if step == "02":
        if not full.empty:
            kept, dropped = filter_affiliation(full, cfg.strict_first_affil)
            full["第一单位命中"] = full["记录ID"].map(kept.set_index("记录ID")["第一单位命中"]).fillna("")
            kept_ids = kept["记录ID"]
            reason = full["记录ID"].map(dropped.set_index("记录ID")["剔除原因"]).fillna("单位筛选通过")
        else:
            full["第一单位命中"] = ""
    elif step == "03":
        if not full.empty:
            kept, dropped, supp = resolve_dates(full, cfg.window_start, cfg.window_end, cfg.keep_imprecise_dates)
            # 保留完整记录，人工恢复被剔除行时不会丢字段。
            resolved, _, _ = resolve_dates(full, cfg.window_start, cfg.window_end, True)
            dates = pd.concat([resolved, dropped], ignore_index=True).drop_duplicates("记录ID").set_index("记录ID")
            for col in ("发表时间", "发表时间精度"):
                full[col] = full["记录ID"].map(dates[col]).fillna("")
            full["发表时间精度"] = full["发表时间"].map(lambda value: parse_date_any(value)[1])
            kept_ids = kept["记录ID"]
            reason = full["记录ID"].map(dropped.set_index("记录ID")["剔除原因"]).fillna("时间筛选通过；不精确日期需核实")
            extras["补充时间提示"] = supp
    elif step in ("04a", "04b", "04c"):
        if step == "04a":
            subset = full[full["来源库"].isin(["SCI", "EI"])]
            kept = pd.concat([_within(subset), full[~full["来源库"].isin(["SCI", "EI"])]])
        elif step == "04b":
            kept = pd.concat([_within(full[full["来源库"] != "CNKI"]), full[full["来源库"] == "CNKI"]])
        else:
            cn = _within(full[full["来源库"] == "CNKI"])
            foreign = _dedup_keys(full[full["来源库"] != "CNKI"])
            duplicate = _cross_dup(cn, foreign, ["_doi"]).astype(bool)
            kept = pd.concat([cn, foreign.loc[~duplicate]])
        kept_ids = kept["记录ID"]
        reason = "自动去重建议；对照 DOI、题名、年份核实保留/剔除；本步以外的数据库直接传递"
    elif step == "04d":
        reason = "总体确认；不重复计算前面已经人工核验的去重决定"
    elif step == "05a":
        result, review = annotate(full, load_roster(cfg.roster_path), None)
        for col in PERSON_COLS:
            full[col] = result[col]
        extras["待人工复核"] = review[review["类型"] != "刊名模糊匹配"]
    elif step == "05b":
        cas = pd.read_excel(cfg.data_reference_dir / "cas_partition.xlsx", dtype=str, keep_default_na=False)
        matcher = JournalMatcher(cas, ["刊名", "刊名规范"], ["ISSN规范", "EISSN规范"], threshold=cfg.fuzzy_journal_threshold)
        # 仅提取本步负责的字段，上一阶段的人工学院/作者修订不会被覆盖。
        empty_roster = pd.DataFrame(columns=["姓名", "性别", "校机构", "拼音", "拼音紧", "姓拼音", "名拼音"])
        result, review = annotate(full, empty_roster, matcher)
        for col in CAS_COLS:
            full[col] = result[col]
        extras["待人工复核"] = review[review["类型"] == "刊名模糊匹配"]
    elif step == "06":
        full = apply_grading(full, Grader(cfg.data_reference_dir, fuzzy_threshold=cfg.fuzzy_journal_threshold, reviewed_cas=True))
        extras["定级填表说明"] = pd.DataFrame(LEGEND, columns=["列", "取值", "含义"])
        reason = "核对14项定级与依据；几区/是否为TOP沿用05b确认值，再计算顶级与重要期刊"
    elif step == "07":
        # 最终统计表本身是核验主表；不制造可修改但不会重新统计的明细副本。
        stats = build_statistics(full, hist_dir=cfg.history_dir)
        overview = stats.pop("01_发文概况")
        return overview, stats
    else:
        raise ValueError(f"未知步骤: {step}")
    return _review(full, kept_ids, reason), extras
