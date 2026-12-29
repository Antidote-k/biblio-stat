from dataclasses import replace
from pathlib import Path
import shutil
import sys
import pandas as pd
import pytest
from test_workflow import cfg
from auto_retrieve.intake import inspect_inputs, input_files, SOURCE_PENDING
from auto_retrieve.ingest import UNIFIED_COLS
from auto_retrieve.workflow import create_run, execute, approve, read_table, locked, refresh, reference_paths, STATE
from auto_retrieve.annotate import load_roster


def test_names_and_mixed_indices_with_cover(cfg,tmp_path):
    project=tmp_path/"期末核验"
    project.mkdir()
    file=project/"任意名字（修订 2）.xlsx"
    with pd.ExcelWriter(file) as wr:
        pd.DataFrame({"备注":["摘要"]}).to_excel(wr,sheet_name="第一页",index=False)
        pd.DataFrame({"Article Title":["A","B","C","D"],"Web of Science Index":[
            "SSCI","Conference Proceedings Citation Index - Science (CPCI-S)",
            "Science Citation Index Expanded (SCI-EXPANDED); Social Science Citation Index (SSCI)",""]}).to_excel(wr,sheet_name="随意 命名",index=False)
    (project/"~$lock.xlsx").write_bytes(b"ignored")
    (project/"坏文件.xlsx").write_bytes(b"broken")
    entries,issues=inspect_inputs(input_files(project),"01")
    assert len(entries)==1 and entries[0].sheet=="随意 命名" and entries[0].fallback==SOURCE_PENDING
    assert len(issues)==1 and "坏文件" in issues[0]
    task=create_run(cfg,project_dir=project)
    opts={str(file):{"sheet":"随意 命名","fallback":"CPCI"}}
    out=execute(task,"01",inputs=[file],raw_options=opts)
    assert read_table(out)["来源库"].tolist()==["SSCI","CPCI","SCI","CPCI"]
    approve(task,"01","测试")
    with pytest.raises(ValueError,match="已有任务"):
        create_run(cfg,project_dir=project)
    after=tmp_path/"迁移后的新目录"
    project.rename(after)
    with locked(after) as (folder,state):
        refresh(folder,state)
        assert state["steps"]["01"]["status"]=="approved"
        assert state["steps"]["01"]["inputs"]==[str(after/file.name)]
        assert state["steps"]["01"]["raw_options"][str(after/file.name)]["fallback"]=="CPCI"
    assert execute(after,"02").exists()


def test_packaged_defaults_across_temp_extractions(cfg,tmp_path,monkeypatch):
    roster,refs=reference_paths()
    assert set(pd.read_csv(roster,nrows=0).columns)=={"姓名","校机构"}
    person=load_roster(roster).iloc[0]
    for name in ["_MEI_first","_MEI_next"]:
        assets=tmp_path/name/"auto_retrieve/assets"
        assets.mkdir(parents=True)
        shutil.copy2(roster,assets/"roster.csv")
        shutil.copytree(refs,tmp_path/name/"data_reference")
    monkeypatch.setattr(sys,"_MEIPASS",str(tmp_path/"_MEI_first"),raising=False)
    proj=tmp_path/"异机任务"
    cfg=replace(cfg,roster_path=tmp_path/"does-not-exist",data_reference_dir=tmp_path/"missing")
    task=create_run(cfg,"05a","07",project_dir=proj)
    row=dict.fromkeys(UNIFIED_COLS,"")
    row.update({"记录ID":"T001","来源库":"SCI","题名":"论文","文献类型":"JA","第一作者":person["姓名"],"第一作者全名":person["姓名"],"刊名":"Polymer Composites","ISSN":"0272-8397"})
    file=task/"王老师交来的 第三版.xlsx"
    pd.DataFrame([row]).to_excel(file,sheet_name="手工整理完",index=False)
    choices,issues=inspect_inputs([file],"05a")
    assert not issues and choices[0].kind=="明细"
    output=execute(task,"05a",inputs=[file],sheet=choices[0].sheet)
    assert read_table(output).iloc[0]["第一作者中文"]==person["姓名"]
    approve(task,"05a","测试")
    monkeypatch.setattr(sys,"_MEIPASS",str(tmp_path/"_MEI_next"))
    for k in ("05b","06","07"):
        output=execute(task,k)
        if k=="06":assert read_table(output).iloc[0]["几区"] in {"1区","2区","3区","4区"}
        approve(task,k,"测试")
    state=(task/STATE).read_text(encoding="utf-8")
    assert "_MEI" not in state and str(tmp_path/"does-not-exist") not in state


def test_empty_and_incompatible_input(tmp_path):
    assert inspect_inputs(input_files(tmp_path),"01")==([],[])
    source=tmp_path/"其他表.xlsx"
    pd.DataFrame({"记录ID":["A"],"题名":["文"]}).to_excel(source,index=False)
    choices,issues=inspect_inputs([source],"06")
    assert not choices and "缺少" in issues[0]
    choices,issues=inspect_inputs([source],"01")
    assert not choices and issues
