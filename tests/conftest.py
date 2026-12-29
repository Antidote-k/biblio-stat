# -*- coding: utf-8 -*-
"""pytest 全局配置。

data_reference/ 的五份参照与 roster.csv 属数据文件，不入库（见 data_reference/README.md）。
缺少参照文件时自动跳过依赖它们的用例；数据放置齐备后全量执行。
"""
import pytest
from pathlib import Path

REFS = ["cas_partition.xlsx", "pkucore_journals.xlsx", "ccf_catalog.xlsx",
        "ei_chinese_journals.xlsx", "excellence_journals.xlsx"]
DATA_DIR = Path(__file__).resolve().parent.parent / "data_reference"

# 依赖五份参照文件的用例名片段（tests 内其余用例使用合成数据，不受影响）
DATA_DEPENDENT = ("test_names_and_mixed_indices_with_cover",
                  "test_packaged_defaults_across_temp_extractions",
                  "test_entire_chain_and_preserved_edits",
                  "test_stats_manual_edits_are_recorded")


def pytest_runtest_setup(item):
    if item.fspath.basename in {"test_portable.py", "test_workflow.py"} \
            and not all((DATA_DIR / n).is_file() for n in REFS) \
            and any(fragment in item.name for fragment in DATA_DEPENDENT):
        pytest.skip("data_reference 缺少定级参照文件（数据不入库，见 data_reference/README.md）")
