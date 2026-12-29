# -*- coding: utf-8 -*-
"""命令行入口（console script: biblio-stat）。

用法：
  biblio-stat doctor     检查依赖与目录/参照表
  biblio-stat build-ref  从分类标准参照原始件构建结构化参照表
  biblio-stat run        新建分步核验流程，仅执行第一步
  biblio-stat wizard     分步核验交互向导
  python -m auto_retrieve <子命令>  同上
"""
from __future__ import annotations

import argparse
import sys
from datetime import date
from pathlib import Path

from .config import load_config


def _parse_window(s: str) -> tuple[date, date]:
    a, b = s.split(":")
    def d(x):
        y, m, dd = x.strip().split("-")
        return date(int(y), int(m), int(dd))
    return d(a), d(b)


def _add_common(p: argparse.ArgumentParser):
    p.add_argument("-c", "--config", help="config.yaml 路径（默认：程序目录下 config.yaml）")
    p.add_argument("--base-dir", dest="base_dir", help="数据工作区目录")
    p.add_argument("--input", dest="literature_dir", help="年度文献库目录")
    p.add_argument("--output", dest="output_dir", help="产物输出目录")
    p.add_argument("--roster", dest="roster_path", help="全校名单.xlsx 路径")
    p.add_argument("--data-ref", dest="data_reference_dir", help="结构化参照表目录")


def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="biblio-stat",
        description="图书馆年度学术成果统计自动化流水线（汇总→筛选→去重→标注→定级→统计）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_doc = sub.add_parser("doctor", help="检查依赖、数据目录与参照表")
    _add_common(p_doc)

    p_ref = sub.add_parser("build-ref", help="构建分类标准参照表")
    _add_common(p_ref)
    p_ref.add_argument("--source", dest="reference_raw_dir", help="分类标准参照原始件目录")

    p_run = sub.add_parser("run", help="新建核验流程，仅执行第一步")
    _add_common(p_run)
    p_run.add_argument("--window", help="时间窗口 START:END，如 2025-11-01:2026-10-31")
    p_run.add_argument("--loose-affil", action="store_true",
                       help="宽松单位筛选（任一单位含我校即保留）")
    p_run.add_argument("--strict-dates", action="store_true",
                       help="丢弃年/月粒度不足的记录（默认保留并进补充时间表）")
    p_wizard = sub.add_parser("wizard", help="交互式分步核验向导（默认入口）")
    _add_common(p_wizard)
    for command, help_text in (("next", "执行下一步，遇待核验步骤即停止"),
                               ("step", "重跑指定步骤，保留旧版本并使下游失效"),
                               ("approve", "确认已人工核验并保存的工作簿"),
                               ("status", "查看进度及失效状态")):
        p = sub.add_parser(command, help=help_text)
        p.add_argument("--run-dir", required=True, type=Path, help="分步核验运行目录")
        if command in ("step", "approve"):
            p.add_argument("--step", required=True,
                           choices=("01", "02", "03", "04a", "04b", "04c", "04d", "05a", "05b", "06", "07"))
        if command == "approve":
            p.add_argument("--reviewer", required=True, help="核验人姓名或标识")
            p.add_argument("--note", default="", help="核验备注")
    return ap


def _overrides(args) -> dict:
    o = {}
    for k in ("base_dir", "literature_dir", "output_dir", "roster_path",
              "data_reference_dir", "reference_raw_dir"):
        v = getattr(args, k, None)
        if v:
            o[k] = Path(v)
    if getattr(args, "window", None):
        s, e = _parse_window(args.window)
        o["window_start"], o["window_end"] = s, e
    if getattr(args, "loose_affil", False):
        o["strict_first_affil"] = False
    if getattr(args, "strict_dates", False):
        o["keep_imprecise_dates"] = False
    return o


def cmd_doctor(cfg) -> int:
    print("== 环境与配置检查 ==")
    for line in cfg.describe():
        print("  " + line)
    ok = True
    # 依赖
    for mod in ("pandas", "openpyxl", "pypinyin", "yaml", "pdfplumber", "docx"):
        try:
            __import__(mod)
            print(f"  [OK] 依赖 {mod}")
        except ImportError:
            print(f"  [缺失] 依赖 {mod}（pip install -r requirements.txt）")
            ok = False
    # 目录
    for label, p in (("文献库目录", cfg.literature_dir),
                     ("名单文件", cfg.roster_path),
                     ("分类标准参照", cfg.reference_raw_dir),
                     ("参照表目录", cfg.data_reference_dir)):
        if p.exists():
            print(f"  [OK] {label}: {p}")
        else:
            print(f"  [缺失] {label}: {p}")
            if label != "分类标准参照":
                ok = False
    # 参照表文件
    for f in ("pkucore_journals.xlsx", "ccf_catalog.xlsx", "excellence_journals.xlsx",
              "cas_partition.xlsx", "ei_chinese_journals.xlsx"):
        p = cfg.data_reference_dir / f
        if p.exists():
            print(f"  [OK] 参照表 {f}")
        else:
            print(f"  [缺失] 参照表 {f}（运行 biblio-stat build-ref 构建）")
            ok = False
    # 文献库文件
    if cfg.literature_dir.exists():
        files = [p.name for p in cfg.literature_dir.iterdir()
                 if p.suffix.lower() in (".xls", ".xlsx", ".csv") and not p.name.startswith("~")]
        print(f"  [{'OK' if files else '警告'}] 文献库文件: {files or '（空，请放入年度导出文件）'}")
    print("== 检查通过 ==" if ok else "== 存在缺失项，请按提示处理 ==")
    return 0 if ok else 1


def cmd_build_ref(cfg) -> int:
    from .refbuild import build_reference_tables
    print("构建分类标准参照表")
    print(f"  源目录: {cfg.reference_raw_dir}")
    print(f"  输出  : {cfg.data_reference_dir}")
    logs = build_reference_tables(cfg.reference_raw_dir, cfg.data_reference_dir)
    for line in logs:
        print("  " + line)
    return 0 if all("[错误]" not in l for l in logs) else 1


def main(argv=None) -> int:
    # Windows 控制台中文输出：统一 UTF-8（配合 run.bat 的 chcp 65001）
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:  # noqa: BLE001
            pass
    argv = list(sys.argv[1:] if argv is None else argv)
    if not argv:
        from .desktop import launch
        return launch()
    args = build_parser().parse_args(argv)
    try:
        if args.cmd in ("next", "step", "approve", "status"):
            from .workflow import execute, approve, status
            if args.cmd in ("next", "step"):
                print(f"完成，请核验：{execute(args.run_dir, getattr(args, 'step', None))}")
            elif args.cmd == "approve":
                approve(args.run_dir, args.step, args.reviewer, args.note)
                print("人工确认已保存。")
            print(status(args.run_dir))
            return 0
        cfg = load_config(args.config, _overrides(args))
        if args.cmd == "doctor":
            return cmd_doctor(cfg)
        if args.cmd == "build-ref":
            return cmd_build_ref(cfg)
        if args.cmd == "wizard":
            from .workflow import wizard
            return wizard(cfg)
        if args.cmd == "run":
            from .workflow import create_run, execute, status
            out = create_run(cfg)
            print(f"新建流程：{out}")
            print(f"第一步完成，请核验：{execute(out)}")
            print(status(out))
            return 0
    except (ValueError, OSError, EOFError, KeyError) as exc:
        print(f"[未继续] {exc}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\n已取消。可重新进入同一流程继续。", file=sys.stderr)
        return 130
    return 2


if __name__ == "__main__":
    sys.exit(main())
