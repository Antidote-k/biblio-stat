from pathlib import Path
from openpyxl import load_workbook
import pytest
from test_workflow import cfg, edit, state
from auto_retrieve.workflow import *
from auto_retrieve.desktop_editor import save_workbook


def test_selected_input_and_range(cfg,tmp_path):
    work = create_run(cfg, "01", "01")
    raw = cfg.literature_dir / "SCI.xlsx"
    (cfg.literature_dir / "不要读取.xlsx").write_bytes(b"ignored")
    first = execute(work, "01", inputs=[raw],output_dir=tmp_path/"separate")
    assert first.is_relative_to(tmp_path/"separate")
    assert len(read_table(first)) == 2
    snap = approve(work,"01","测试")
    with pytest.raises(ValueError,match="范围"):
        execute(work,"02")
    run = create_run(cfg,"02","03")
    with pytest.raises(ValueError,match="中间"):
        execute(run,"02")
    out = execute(run,"02",inputs=[snap],sheet=SHEET)
    wb = load_workbook(out)
    ws = wb[SHEET]
    col = [x.value for x in ws[1]].index("题名")+1
    ws.cell(2,col,"内置编辑器修订")
    save_workbook(wb,out,sha(out))
    approve(run,"02","人工核验")
    out3 = execute(run,"03")
    assert read_table(out3).iloc[0]["题名"] == "内置编辑器修订"
    edit(snap,"题名","外部输入变化")
    status(run)
    assert state(run)["steps"]["02"]["status"] == "stale"
    assert state(run)["steps"]["03"]["status"] == "stale"


def test_wrong_sheet_and_conflict(cfg,tmp_path):
    baseline=create_run(cfg)
    raw=execute(baseline)
    run=create_run(cfg,"02","03")
    with pytest.raises(ValueError,match="缺少"):
        execute(run,"02",inputs=[raw],sheet="导入日志")
    book=load_workbook(raw)
    old=sha(raw)
    edit(raw,"题名","外部编辑")
    with pytest.raises(ValueError,match="其他程序"):
        save_workbook(book,raw,old)
    assert read_table(raw).iloc[0]["题名"]=="外部编辑"

