from datetime import date
import json
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from auto_retrieve.config import Config
from auto_retrieve.workflow import (create_run, execute, approve, status, IDS, STATE,
                                   read_table, SHEET)


@pytest.fixture
def cfg(tmp_path):
    lit = tmp_path / "input"
    lit.mkdir()
    pd.DataFrame([
        {"Article Title": "Study A", "Authors": "张三", "Addresses": "中国民航大学理学院",
         "Source Title": "Example", "Publication Type": "J", "Publication Date": "2026-03-01",
         "Publication Year": "2026", "DOI": "10.1/a"},
        {"Article Title": "Study B", "Authors": "李四", "Addresses": "Other University",
         "Source Title": "Example", "Publication Type": "J", "Publication Date": "2026-04-01",
         "Publication Year": "2026", "DOI": "10.1/b"},
    ]).to_excel(lit / "SCI.xlsx", index=False)
    roster = tmp_path / "roster.xlsx"
    pd.DataFrame([["张三", "男", "理学院"]], columns=["姓名", "性别", "校机构"]).to_excel(roster, index=False)
    return Config(config_dir=tmp_path, literature_dir=lit, roster_path=roster,
                  data_reference_dir=Path(__file__).resolve().parent.parent / "data_reference",
                  output_dir=tmp_path / "output", window_start=date(2025, 11, 1), window_end=date(2026, 10, 31))


def edit(path, field, value, row=2):
    wb = load_workbook(path)
    ws = wb[SHEET]
    col = [c.value for c in ws[1]].index(field) + 1
    ws.cell(row, col, value)
    wb.save(path)
    wb.close()


def state(run):
    return json.loads((run / STATE).read_text(encoding="utf-8"))


def test_gate_roundtrip_and_stale(cfg):
    run = create_run(cfg)
    first = execute(run)
    with pytest.raises(ValueError, match="等待人工核验"):
        execute(run)
    edit(first, "题名", "Human title")
    approve(run, "01", "测试员")
    second = execute(run)
    assert read_table(second).iloc[0]["题名"] == "Human title"
    # Restore a record suggested for exclusion using the full row in the same table.
    edit(second, "审核决定", "保留", row=3)
    approve(run, "02", "测试员")
    third = execute(run)
    assert len(read_table(third)) == 2
    edit(first, "题名", "Changed again")
    with pytest.raises(ValueError, match="等待人工核验"):
        execute(run)
    s = state(run)
    assert s["steps"]["01"]["status"] == "review"
    assert s["steps"]["03"]["status"] == "stale"
    approve(run, "01", "测试员")
    new_second = execute(run)
    assert new_second != second and second.exists()
    assert read_table(new_second).iloc[0]["题名"] == "Changed again"


@pytest.mark.parametrize("field,value", [("记录ID", "new-id"), ("审核决定", "maybe"), ("题名", "=1+1")])
def test_bad_edits_rejected(cfg, field, value):
    run = create_run(cfg)
    path = execute(run)
    edit(path, field, value)
    with pytest.raises(ValueError):
        approve(run, "01", "测试员")
    assert state(run)["steps"]["01"]["status"] == "review"


def test_source_and_snapshot_changes(cfg):
    run = create_run(cfg)
    execute(run)
    snapshot = approve(run, "01", "测试员")
    edit(snapshot, "题名", "tamper")
    assert "确认快照" in status(run)
    with pytest.raises(ValueError, match="尚未有效确认"):
        execute(run, "02")
    execute(run, "01")
    approve(run, "01", "测试员")
    original = cfg.literature_dir / "SCI.xlsx"
    raw = pd.read_excel(original)
    raw.loc[0, "Article Title"] = "New source"
    raw.to_excel(original, index=False)
    status(run)
    assert state(run)["steps"]["01"]["status"] == "stale"


@pytest.mark.parametrize("exclude_all", [False, True])
def test_entire_chain_and_preserved_edits(cfg, exclude_all):
    run = create_run(cfg)
    for key in IDS:
        path = execute(run)
        if key == "01" and exclude_all:
            edit(path, "审核决定", "剔除", row=2)
            edit(path, "审核决定", "剔除", row=3)
        if key == "05a" and not exclude_all:
            edit(path, "标注学院", "人工确认学院")
        if key in ("05b", "06") and not exclude_all:
            assert read_table(path).iloc[0]["标注学院"] == "人工确认学院"
        if key == "05b" and not exclude_all:
            edit(path, "最高分区", "2")
            edit(path, "是否TOP", "是")
        if key == "06" and not exclude_all:
            row = read_table(path).iloc[0]
            assert row["几区"] == "2区" and row["是否为TOP"] == "是"
            assert row["顶级期刊（TOP期刊、领军期刊）"] == "是"
            assert row[[c for c in row.index if c.startswith("重要期刊")][0]] == "是"
        if key == "07":
            overview = read_table(path).set_index("指标")
            assert overview.loc["文献总量（去重后）", "数值"] == ("0" if exclude_all else "1")
        approve(run, key, "测试员", "自动化测试场景")
    assert "全部步骤已核验确认" in status(run)


def test_dedup_decisions_pass_between_layers(cfg):
    run = create_run(cfg)
    for key in IDS[:3]:
        path = execute(run)
        if key == "02":
            edit(path, "审核决定", "保留", row=3)
        approve(run, key, "测试员")
    path = execute(run)  # 04a
    edit(path, "审核决定", "剔除", row=2)
    approve(run, "04a", "测试员")
    next_path = execute(run)
    assert list(read_table(next_path)["记录ID"]) == ["R00002"]


def test_stats_manual_edits_are_recorded(cfg):
    run = create_run(cfg)
    for key in IDS[:-1]:
        execute(run)
        approve(run, key, "测试员")
    path = execute(run)
    edit(path, "数值", 999)
    snap = approve(run, "07", "测试员")
    assert read_table(snap).iloc[0]["数值"] == "999"
    assert state(run)["steps"]["07"]["edited"]


def test_cli_run_only_first_step(cfg):
    from auto_retrieve.cli import main
    assert main(["run", "--input", str(cfg.literature_dir), "--output", str(cfg.output_dir)]) == 0
    run = next(cfg.output_dir.iterdir())
    assert state(run)["steps"]["01"]["status"] == "review"
    assert state(run)["steps"]["02"]["status"] == "pending"
    assert main(["next", "--run-dir", str(run)]) == 1
    assert main(["approve", "--run-dir", str(run), "--step", "01", "--reviewer", "测试员"]) == 0
    assert main(["next", "--run-dir", str(run)]) == 0


def test_frozen_config_location(tmp_path, monkeypatch):
    import sys
    from auto_retrieve.config import _project_dir
    dist = tmp_path / "dist"
    dist.mkdir()
    (tmp_path / "auto_retrieve").mkdir()
    (tmp_path / "config.yaml").write_text("{}", encoding="utf-8")
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "executable", str(dist / "biblio-stat.exe"))
    assert _project_dir() == tmp_path
    (dist / "config.yaml").write_text("{}", encoding="utf-8")
    assert _project_dir() == dist
