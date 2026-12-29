"""磁盘检查点、人工作业确认及数据依赖失效管理。"""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import sys
from contextlib import contextmanager
from dataclasses import asdict
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation

from .excel_input import external_table
from .config import Config
from .grade import GRADE_COLS
from .stage_ops import compute, DECISION, NOTE
from .utils import write_excel

STEPS = [
    ("01", "原始数据汇总"), ("02", "筛选单位"), ("03", "筛选时间"),
    ("04a", "SCI-EI去重"), ("04b", "国际检索去重"), ("04c", "中外文去重"),
    ("04d", "去重总体确认"), ("05a", "学院与第一作者标注"),
    ("05b", "分区与学科标注"), ("06", "期刊定级"), ("07", "统计分析"),
]
IDS = [key for key, _ in STEPS]
NAMES = dict(STEPS)
SHEET = "核验主表"
STATE = "流程状态.json"
REFS = ["cas_partition.xlsx", "pkucore_journals.xlsx", "ccf_catalog.xlsx",
        "excellence_journals.xlsx", "ei_chinese_journals.xlsx"]
LABELS = {"pending": "未执行", "review": "等待人工核验", "approved": "已确认",
          "stale": "已失效，需要重跑"}


def now():
    return datetime.now().astimezone().isoformat(timespec="seconds")


def sha(path):
    h = hashlib.sha256()
    with Path(path).open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def reference_paths():
    base = Path(getattr(sys,"_MEIPASS",Path(__file__).resolve().parents[1]))
    roster = base/"auto_retrieve"/"assets"/"roster.csv"
    if not roster.is_file():
        # 开源仓库不含真实人员名单：缺少 roster.csv 时回退到示例模板
        roster = base/"auto_retrieve"/"assets"/"roster.template.csv"
    return roster, base/"data_reference"


def project_paths(obj, folder, decode=False):
    """只转换新工程中属于本工程的路径，跨盘移动后仍可恢复。"""
    if isinstance(obj, list):
        return [project_paths(x,folder,decode) for x in obj]
    if isinstance(obj, dict):
        return {project_paths(k,folder,decode):project_paths(v,folder,decode) for k,v in obj.items()}
    if not isinstance(obj,str):
        return obj
    if decode:
        if obj.startswith("@工程/"):
            return str(folder / obj[len("@工程/"):])
    elif obj == str(folder) or obj.startswith(str(folder) + os.sep):
        return "@工程/" + str(Path(obj).relative_to(folder)).replace(os.sep,"/")
    return obj


def task_deps(step,cfg,inputs,state):
    values = dependencies(step,cfg,inputs)
    if state.get("portable"):
        roster, refs = reference_paths()
        for key in list(values):
            path=Path(key)
            if path == roster or path.parent == refs:
                values["内置参照/" + path.name]=values.pop(key)
    return values


def save(run_dir, state):
    temp = run_dir / (STATE + ".tmp")
    temp.write_text(json.dumps(project_paths(state,run_dir) if state.get("portable") else state, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(temp, run_dir / STATE)


@contextmanager
def locked(run_dir):
    run_dir = Path(run_dir).resolve()
    if not (run_dir / STATE).is_file():
        raise ValueError(f"不是分步运行目录（缺少 {STATE}）：{run_dir}")
    lock = run_dir / "流程.lock"
    try:
        fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError:
        raise ValueError("该流程正在操作中。若程序曾异常中断，请确认没有其他进程后删除 流程.lock。") from None
    try:
        os.close(fd)
        state = json.loads((run_dir / STATE).read_text(encoding="utf-8"))
        if state.get("version") != 1:
            raise ValueError("不支持的流程状态版本。")
        if state.get("portable"):
            state = project_paths(state,run_dir,True)
        yield run_dir, state
    finally:
        lock.unlink(missing_ok=True)


def config_from(state):
    data = dict(state["config"])
    if state.get("portable"):
        data["roster_path"], data["data_reference_dir"] = reference_paths()
    for key in ("window_start", "window_end"):
        data[key] = date.fromisoformat(data[key])
    return Config(**data)


def dependencies(step, cfg, inputs=()):
    paths = []
    if step == "01" and inputs:
        paths = []
    elif step == "01":
        if not cfg.literature_dir.is_dir():
            raise ValueError(f"文献库目录不存在：{cfg.literature_dir}")
        paths = [p for p in cfg.literature_dir.iterdir()
                 if p.suffix.lower() in (".xlsx", ".xls", ".csv") and not p.name.startswith("~")]
        if not paths:
            raise ValueError("文献库没有可导入的文件。")
    elif step == "05a":
        paths = [cfg.roster_path]
    elif step == "05b":
        paths = [cfg.data_reference_dir / "cas_partition.xlsx"]
    elif step == "06":
        paths = [cfg.data_reference_dir / name for name in REFS]
    elif step == "07":
        paths = [p for p in cfg.history_dir.glob("*.xlsx") if not p.name.startswith("~")]
    result = {}
    for path in sorted(set(paths) | {Path(item) for item in inputs}):
        if not path.is_file():
            raise ValueError(f"本步需要的文件不存在：{path}")
        result[str(path.resolve())] = sha(path)
    return result


def event(state, action, step, **details):
    state["events"].append({"time": now(), "action": action, "step": step, **details})


def invalidate_after(state, step):
    for key in IDS[IDS.index(step) + 1:]:
        rec = state["steps"][key]
        if rec["status"] != "pending":
            rec["status"] = "stale"
            rec["reason"] = f"上游步骤 {step} 已变动"


def refresh(run_dir, state):
    """检查整个有效链，避免只检查直接前驱而漏掉更早的修订。"""
    cfg = config_from(state)
    for key in IDS:
        rec = state["steps"][key]
        if rec["status"] not in ("review", "approved"):
            continue
        try:
            changed = task_deps(key,cfg,rec.get("inputs",()),state) != rec["dependencies"]
        except (OSError, ValueError):
            changed = True
        if changed:
            rec.update(status="stale", reason="原始输入、名单或参照文件变动")
            invalidate_after(state, key)
            event(state, "依赖变动", key)
        elif not (run_dir / rec["file"]).is_file():
            rec.update(status="stale", reason="本步工作簿丢失")
            invalidate_after(state, key)
            event(state, "文件丢失", key)
        elif rec["status"] == "approved":
            snapshot = run_dir / rec["snapshot"]
            if not snapshot.is_file() or sha(snapshot) != rec["approved_hash"]:
                rec.update(status="stale", reason="确认快照丢失或被修改")
                invalidate_after(state, key)
                event(state, "确认快照异常", key)
            elif sha(run_dir / rec["file"]) != rec["approved_hash"]:
                rec.update(status="review", reason="已确认工作簿再次修改，需重新确认")
                invalidate_after(state, key)
                event(state, "人工修订后撤销确认", key)
    save(run_dir, state)


def create_run(cfg, start="01", target="07", *, project_dir=None):
    if start not in IDS or target not in IDS or IDS.index(start) > IDS.index(target):
        raise ValueError("结束步骤必须在起始步骤之后或与其相同。")
    if cfg.window_start > cfg.window_end:
        raise ValueError("时间窗口起始日期不能晚于结束日期。")
    root = cfg.output_dir.resolve()
    conf = asdict(cfg)
    if project_dir is not None:
        run_dir = Path(project_dir).expanduser().resolve()
        run_dir.mkdir(parents=True,exist_ok=True)
        if (run_dir / STATE).exists():
            raise ValueError("这个文件夹已有任务。请用“打开任务”继续，或另选新文件夹。")
        roster, refs=reference_paths()
        if not roster.is_file() or not all((refs/name).is_file() for name in REFS):
            raise ValueError("应用的内置参照不完整，请使用完整发行版 EXE。")
        conf.update(config_dir=run_dir, base_dir=run_dir, literature_dir=run_dir,
                    output_dir=run_dir,history_dir=run_dir/"历史数据",reference_raw_dir=run_dir/"分类标准参照",
                    roster_path="内置人员名单",data_reference_dir="内置定级参照")
    else:
        root.mkdir(parents=True, exist_ok=True)
        run_dir = root / ("分步核验_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f"))
        run_dir.mkdir()
        bundle = getattr(sys, "_MEIPASS", None)
        if bundle and cfg.data_reference_dir.resolve().is_relative_to(Path(bundle).resolve()):
            saved = run_dir / "任务参照表"
            shutil.copytree(cfg.data_reference_dir, saved)
            conf["data_reference_dir"] = saved
    for key, value in conf.items():
        if isinstance(value, Path):
            conf[key] = str(value.resolve())
        elif isinstance(value, date):
            conf[key] = value.isoformat()
    state = {"version": 1, "portable": project_dir is not None, "created": now(), "config": conf, "start": start, "target": target,
             "steps": {key: {"status": "pending", "revision": 0} for key in IDS}, "events": []}
    if project_dir is not None:
        # 独占创建，不覆盖已经建立的工程或其输入文件。
        with (run_dir / STATE).open("x",encoding="utf-8") as handle:
            json.dump(project_paths(state,run_dir),handle,ensure_ascii=False,indent=2)
        return run_dir
    save(run_dir, state)
    (run_dir / "核验说明.txt").write_text(
        "每次只执行一步。编辑该步 Excel 的「核验主表」，保存并关闭 Excel 后确认。\n"
        "保留/剔除只改「审核决定」，修订理由可写「人工备注」。不要增删记录、改记录ID或改表头。\n"
        "辅助表是只读提示，修改不会传到下一步。最终统计可直接修订，也可从明细重算。\n"
        "每次确认保存快照；更改上游会撤销确认并使下游失效；重跑保留旧版本。\n"
        "配置已固定在流程状态中；变更时间窗口或目录请新建流程。不要手改流程状态。\n",
        encoding="utf-8")
    return run_dir


def read_table(path):
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        if SHEET not in book.sheetnames:
            raise ValueError(f"缺少「{SHEET}」工作表。")
        ws = book[SHEET]
        headers = [cell.value for cell in next(ws.iter_rows())]
        if len(headers) != len(set(headers)) or None in headers:
            raise ValueError("核验主表有重复或空表头。")
        for row in ws.iter_rows(min_row=2):
            if any(cell.data_type == "f" for cell in row):
                raise ValueError("核验主表含公式；请先粘贴为值后再确认，避免读取未计算结果。")
    finally:
        book.close()
    return pd.read_excel(path, sheet_name=SHEET, dtype=str, keep_default_na=False, engine="openpyxl")


def validate(path, rec, key):
    df = read_table(path)
    missing = set(rec["columns"]) - set(df.columns)
    if missing:
        raise ValueError("缺少原有字段：" + "、".join(sorted(missing)))
    if key == "07":
        if df["指标"].str.strip().eq("").any():
            raise ValueError("统计概况中有空指标，请检查。")
        return df
    ids = df["记录ID"].astype(str)
    if ids.str.strip().eq("").any() or ids.duplicated().any():
        raise ValueError("记录ID为空或重复。请恢复原ID。")
    if set(ids) != set(rec["record_ids"]):
        raise ValueError("记录被增删或ID被修改。请恢复记录，用「审核决定」标记保留/剔除。新增原始记录需重跑01。")
    if not df[DECISION].isin(["保留", "剔除"]).all():
        raise ValueError("审核决定只能填写「保留」或「剔除」，不能留空。")
    active = df[df[DECISION] == "保留"]
    if active["题名"].str.strip().eq("").any() or active["来源库"].str.strip().eq("").any():
        raise ValueError("保留记录的题名、来源库不能为空。")
    if key == "06" and active[GRADE_COLS].apply(lambda col: col.str.strip().eq("")).any().any():
        raise ValueError("保留记录的14项定级字段不能留空。")
    return df


def active_steps(state):
    return IDS[IDS.index(state.get("start", "01")):IDS.index(state.get("target", "07"))+1]


def set_target(run_dir, target):
    with locked(run_dir) as (run_dir, state):
        if target not in IDS or IDS.index(target) < IDS.index(state.get("start", "01")):
            raise ValueError("结束步骤早于起始步骤。")
        state["target"] = target
        save(run_dir, state)


def prior_ready(state, key):
    steps = active_steps(state)
    if key not in steps:
        raise ValueError("所选步骤超出本任务的起止范围。")
    for prev in steps[:steps.index(key)]:
        if state["steps"][prev]["status"] != "approved":
            raise ValueError(f"步骤 {prev} 尚未有效确认；请先处理该步。")


def execute(run_dir, step=None, *, inputs=(), sheet=None, output_dir=None, raw_options=None):
    with locked(run_dir) as (run_dir, state):
        refresh(run_dir, state)
        if step is None:
            step = next((key for key in active_steps(state) if state["steps"][key]["status"] != "approved"), None)
            if step is None:
                raise ValueError("全部步骤已经确认完成。")
            if state["steps"][step]["status"] == "review":
                raise ValueError(f"步骤 {step} 正等待人工核验；确认后才可继续。")
        if step not in IDS:
            raise ValueError(f"未知步骤：{step}")
        prior_ready(state, step)
        cfg = config_from(state)
        inputs = [Path(p).resolve() for p in inputs]
        if len(set(inputs)) != len(inputs) or any(p.suffix.lower() not in (".xls", ".xlsx") for p in inputs):
            raise ValueError("请选择不同的 Excel 工作簿（.xls 或 .xlsx）。")
        if step != "01" and len(inputs) > 1:
            raise ValueError("该步骤需要一份完整的明细工作簿。")
        deps = task_deps(step, cfg, inputs,state)
        input_info = None
        df = None
        if inputs and step != "01":
            df = external_table(inputs[0], sheet, step)
            input_info = {"file": str(inputs[0]), "sheet": sheet, "sha256": deps[str(inputs[0])]}
        elif step == "01" and inputs:
            input_info = {"file": "、".join(str(p) for p in inputs)}
        elif step != "01":
            if step == state.get("start", "01"):
                raise ValueError("从中间步骤开始时，请选择已经核验的 Excel 明细表。")
            prev = state["steps"][IDS[IDS.index(step) - 1]]
            source = run_dir / prev["snapshot"]
            input_info = {"file": prev["snapshot"], "sha256": prev["approved_hash"]}
            df = read_table(source)
            df = df[df[DECISION] == "保留"].drop(columns=[DECISION, NOTE, "本步建议依据"], errors="ignore").reset_index(drop=True)
        table, extras = compute(step, df, cfg, raw_files=inputs or None, raw_options=raw_options)
        rev = state["steps"][step]["revision"] + 1
        base = Path(output_dir).resolve() if output_dir else run_dir
        if base != run_dir:
            base = base / run_dir.name
        folder = base / f"{step}_{NAMES[step]}" / f"v{rev:03d}"
        while folder.exists():
            rev += 1
            folder = folder.parent / f"v{rev:03d}"
        folder.mkdir(parents=True)
        path = folder / f"{step}_{NAMES[step]}.xlsx"
        guide = pd.DataFrame({"说明": [
            f"本步：{step} {NAMES[step]}；唯一数据入口为「{SHEET}」。",
            "人工修改字段、审核决定；请勿增删行、修改ID或表头。辅助表只作提示。",
            "保存修改后，在工作台点击“确认本步”，再继续下一步。",
            "本步接收上一确认快照；旧版本保留，上游变更将阻断旧下游。",
            "07统计表可编辑。直接修改汇总值仅作用于本版统计；重跑后需重新核对。",
            f"输入：{input_info['file'] if input_info else cfg.literature_dir}",
        ]})
        write_excel(path, {SHEET: table, "核验说明": guide, **extras})
        if step != "07":
            book = load_workbook(path)
            ws = book[SHEET]
            col = list(table.columns).index(DECISION) + 1
            validation = DataValidation(type="list", formula1='"保留,剔除"', allow_blank=False)
            validation.errorTitle = "请选择审核决定"
            validation.error = "只能选择保留或剔除。"
            validation.showErrorMessage = True
            ws.add_data_validation(validation)
            if len(table):
                validation.add(f"{ws.cell(2, col).coordinate}:{ws.cell(len(table)+1, col).coordinate}")
            book.save(path)
            book.close()
        # 计算期间依赖若有变化，拒绝登记该结果。
        if task_deps(step, cfg, inputs,state) != deps:
            raise ValueError("执行过程中外部输入发生变动，请重试本步。")
        refresh(run_dir, state)
        prior_ready(state, step)
        rec = {"status": "review", "revision": rev, "file": str(path.relative_to(run_dir) if path.is_relative_to(run_dir) else path),
               "generated_hash": sha(path), "dependencies": deps, "input": input_info, "inputs": [str(p) for p in inputs], "sheet": sheet, "raw_options": raw_options or {},
               "destination": str(Path(output_dir).resolve()) if output_dir else None,
               "columns": list(table.columns), "record_ids": list(table["记录ID"]) if step != "07" else [],
               "rows": len(table), "created": now()}
        state["steps"][step] = rec
        invalidate_after(state, step)
        event(state, "执行", step, file=rec["file"], input=input_info, rows=len(table), revision=rev)
        save(run_dir, state)
        return path


def approve(run_dir, step, reviewer, note=""):
    if not reviewer.strip():
        raise ValueError("请填写核验人姓名或标识。")
    with locked(run_dir) as (run_dir, state):
        refresh(run_dir, state)
        if step not in IDS:
            raise ValueError(f"未知步骤：{step}")
        prior_ready(state, step)
        rec = state["steps"][step]
        if rec["status"] != "review":
            raise ValueError(f"步骤 {step} 当前为 {LABELS[rec['status']]}，不能确认。")
        path = run_dir / rec["file"]
        before = sha(path)
        df = validate(path, rec, step)
        snapshot = path.parent / ("已确认_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".xlsx")
        shutil.copy2(path, snapshot)
        if sha(snapshot) != before or sha(path) != before:
            raise ValueError("确认期间文件被修改，请关闭 Excel 后重试。")
        rec.update(status="approved", approved_hash=before, snapshot=str(snapshot.relative_to(run_dir) if snapshot.is_relative_to(run_dir) else snapshot),
                   reviewer=reviewer.strip(), note=note, approved_at=now(), edited=before != rec["generated_hash"],
                   kept=int(df[DECISION].eq("保留").sum()) if step != "07" else None)
        event(state, "人工确认", step, reviewer=reviewer.strip(), note=note, sha256=before,
              snapshot=rec["snapshot"], kept=rec["kept"], edited=rec["edited"])
        save(run_dir, state)
        return snapshot


def status(run_dir):
    with locked(run_dir) as (run_dir, state):
        refresh(run_dir, state)
        lines = [f"运行目录：{run_dir}", "配置固定于创建时；后续命令沿用本次配置。"]
        first = None
        for key in active_steps(state):
            name = NAMES[key]
            rec = state["steps"][key]
            lines.append(f"{key:>3} {name}：{LABELS[rec['status']]}" + (f"（{rec['reason']}）" if rec.get("reason") and rec["status"] != "approved" else ""))
            if first is None and rec["status"] != "approved":
                first = key
        if first:
            rec = state["steps"][first]
            if rec["status"] == "review":
                lines += [f"请核验：{run_dir / rec['file']}",
                          f'确认命令：python -m auto_retrieve approve --run-dir "{run_dir}" --step {first} --reviewer "核验人"']
            else:
                lines.append(f'下一步：python -m auto_retrieve next --run-dir "{run_dir}"')
        else:
            lines += ["全部步骤已核验确认。", f"目标产物：{run_dir / state['steps'][active_steps(state)[-1]]['file']}"]
        return "\n".join(lines)


def wizard(cfg):
    """控制台向导：支持关闭后重新选择运行目录继续。"""
    runs = sorted([p.parent for p in cfg.output_dir.glob(f"分步核验_*/{STATE}")], reverse=True)
    print("分步核验向导：0 新建流程；或选择下列已有流程继续。")
    for i, path in enumerate(runs, 1):
        print(f"  {i}. {path}")
    choice = input("输入编号（直接回车退出）：").strip()
    if not choice:
        return 0
    if not choice.isdigit() or int(choice) > len(runs):
        raise ValueError("无效编号。")
    run_dir = create_run(cfg) if choice == "0" else runs[int(choice) - 1]
    print(status(run_dir))
    while True:
        print("\n1 执行下一步  2 确认当前步骤  3 查看状态  4 重跑指定步骤  0 退出")
        action = input("请选择：").strip()
        try:
            if action == "0" or not action:
                return 0
            if action == "1":
                print(f"完成，请打开并核验：{execute(run_dir)}")
            elif action == "2":
                # refresh 同时验证依赖，实际确认仍在锁内再做校验。
                print(status(run_dir))
                state = json.loads((run_dir / STATE).read_text(encoding="utf-8"))
                key = next((k for k in active_steps(state) if state["steps"][k]["status"] != "approved"), None)
                if key is None:
                    print("全部步骤已确认。")
                    continue
                reviewer = input("已核验并保存关闭 Excel 后，输入核验人（回车取消）：").strip()
                if reviewer:
                    note = input("核验备注（可留空）：").strip()
                    approve(run_dir, key, reviewer, note)
                    print("确认已保存。选择1可执行下一步。")
            elif action == "3":
                print(status(run_dir))
            elif action == "4":
                key = input("输入要重跑的步骤编号（保留旧版本，后续结果将失效）：").strip()
                print(f"完成，请核验：{execute(run_dir, key)}")
            else:
                print("无效选项。")
        except (ValueError, OSError) as exc:
            print(f"[未继续] {exc}")
