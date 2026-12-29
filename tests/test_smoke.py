# -*- coding: utf-8 -*-
"""冒烟测试：python -m pytest tests/ 或 python tests/test_smoke.py"""
from __future__ import annotations

import sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from auto_retrieve.utils import (in_window, is_cauc_affil, norm_doi,  # noqa: E402
                                 norm_journal, norm_title, parse_date_any)
from auto_retrieve.filters import _dedup_keys, _mark_dups  # noqa: E402
from auto_retrieve.grade import GRADE_COLS, Grader  # noqa: E402
import pandas as pd  # noqa: E402


def test_norm():
    assert norm_doi("https://doi.org/10.1021/ABC. ") == "10.1021/abc"
    assert norm_journal("Journal of the Aeronautical Sciences (Print)") == "journal of aeronautical sciences"
    assert norm_title("A  Study: On X-Y!") == "a study on x y"
    assert norm_journal("The  Lancet") == "lancet"


def test_cauc():
    assert is_cauc_affil("Civil Aviation University of China, Tianjin")
    assert is_cauc_affil("College of Science, Civil, Aviation University of China")
    assert is_cauc_affil("中国民航大学航空工程学院")
    assert not is_cauc_affil("Beihang University")


def test_dates():
    d, p, s = parse_date_any("JAN 29", "2025")
    assert (d, p, s) == (date(2025, 1, 29), "day", "2025-01-29")
    d, p, s = parse_date_any("2026-08-01 00:00:00")
    assert s == "2026-08-01" and p == "day"
    d, p, s = parse_date_any("OCT 2026")
    assert s == "2026-10" and p == "month"
    assert in_window("2026-10", date(2025, 11, 1), date(2026, 10, 31)) is True
    assert in_window("2025-05-02", date(2025, 11, 1), date(2026, 10, 31)) is False
    assert in_window("2026", date(2025, 11, 1), date(2026, 10, 31)) is None


def test_dedup():
    df = pd.DataFrame([
        {"记录ID": "A", "来源库": "SCI", "题名": "Study of X", "年份": "2026", "DOI": "10.1/x", "第一作者": "Zhang, W"},
        {"记录ID": "B", "来源库": "EI", "题名": "study of  X!", "年份": "2026", "DOI": "", "第一作者": "Zhang, W"},
        {"记录ID": "C", "来源库": "CNKI", "题名": "另一篇", "年份": "2026", "DOI": "", "第一作者": "李四"},
    ])
    d = _dedup_keys(df)
    dup = _mark_dups(d, ["_doi"]) | _mark_dups(d, ["_ty"])
    assert bool(dup.iloc[1]) is True   # B 与 A 题名+年重复
    assert bool(dup.iloc[2]) is False


def test_grader_tokens():
    gr = Grader(ROOT / "data_reference")
    if gr.cas is None:
        print("  (跳过 grader 测试：缺参照表)")
        return
    row = {"刊名": "Polymer Composites", "刊名简称": "", "ISSN": "0272-8397",
           "EISSN": "", "文献类型": "JA", "会议名称": "", "来源库": "EI"}
    r = gr.grade_one(pd.Series(row))
    assert r["几区"] in ("1区", "2区", "3区", "4区")
    assert r["CCF会议评级"] == "不适用-非会议论文"
    assert r["顶级期刊（TOP期刊、领军期刊）"] in ("是", "否")
    conf = {"刊名": "Proc. X", "刊名简称": "", "ISSN": "", "EISSN": "",
            "文献类型": "CA", "会议名称": "7th International Conference on Digital Society and Artificial Intelligence, DSAI 2026",
            "来源库": "EI"}
    r2 = gr.grade_one(pd.Series(conf))
    assert r2["几区"] == "不适用-会议论文"
    assert r2["CCF会议评级"] == "未收录-不在CCF目录"
    assert r2["定级依据说明"]
    # 14 列无空值
    for c in GRADE_COLS:
        assert str(r2[c]).strip() != ""


if __name__ == "__main__":
    fns = [v for k, v in sorted(globals().items()) if k.startswith("test_") and callable(v)]
    failed = 0
    for fn in fns:
        try:
            fn()
            print(f"[PASS] {fn.__name__}")
        except AssertionError as e:
            failed += 1
            print(f"[FAIL] {fn.__name__}: {e}")
    sys.exit(1 if failed else 0)
