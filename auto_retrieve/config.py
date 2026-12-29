# -*- coding: utf-8 -*-
"""配置：路径与统计口径全部可外置（config.yaml / CLI 参数覆盖）。

路径解析规则：
  - config.yaml 中的相对路径相对于配置文件所在目录解析；
  - 未配置时按默认布局推断（工程目录 + 上级数据工作区）；
  - CLI 参数优先于配置文件。
"""
from __future__ import annotations

import sys
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

try:
    import yaml
except ImportError:  # pragma: no cover
    yaml = None


def _project_dir() -> Path:
    """工程目录：源码运行=包上级；打包 exe=exe 所在目录（config.yaml/参照表随 exe 部署）。"""
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        # 工程内 dist/exe 直接双击时复用工程配置；独立部署仍优先读取exe旁配置。
        if not (exe_dir / "config.yaml").exists() and exe_dir.name.lower() == "dist":
            project = exe_dir.parent
            if (project / "config.yaml").is_file() and (project / "auto_retrieve").is_dir():
                return project
        return exe_dir
    return Path(__file__).resolve().parent.parent


# 工程根目录（自检索脚本工程构建区/ 或 exe 部署目录）
PROJECT_DIR = _project_dir()


@dataclass
class Config:
    config_dir: Path = PROJECT_DIR
    base_dir: Path = field(default=None)          # 数据工作区
    literature_dir: Path = field(default=None)    # 年度综合文献库（人工）
    roster_path: Path = field(default=None)       # 全校名单.xlsx
    reference_raw_dir: Path = field(default=None)  # 分类标准参照（原始件）
    data_reference_dir: Path = field(default=None)  # 参照表（构建产物）
    output_dir: Path = field(default=None)
    history_dir: Path = field(default=None)       # 历年总表（可选）
    window_start: date = date(2025, 11, 1)
    window_end: date = date(2026, 10, 31)
    keep_imprecise_dates: bool = True
    strict_first_affil: bool = True
    fuzzy_journal_threshold: float = 0.86

    def __post_init__(self):
        c = Path(self.config_dir)
        self.base_dir = Path(self.base_dir) if self.base_dir else c.parent
        b = Path(self.base_dir)
        self.literature_dir = self._p(self.literature_dir, b / "年度综合文献库（人工）")
        self.roster_path = self._p(self.roster_path, b / "名单参照" / "全校名单.xlsx")
        self.reference_raw_dir = self._p(self.reference_raw_dir, b / "分类标准参照")
        default_refs = c / "data_reference"
        if not default_refs.exists() and getattr(sys,"frozen",False):
            default_refs = Path(getattr(sys,"_MEIPASS",c)) / "data_reference"
        self.data_reference_dir = self._p(self.data_reference_dir, default_refs)
        self.output_dir = self._p(self.output_dir, c / "output")
        self.history_dir = self._p(self.history_dir, b / "历史数据")

    def _p(self, value, default: Path) -> Path:
        if not value:
            return Path(default)
        p = Path(value)
        return p if p.is_absolute() else (Path(self.config_dir) / p).resolve()

    def describe(self) -> list[str]:
        return [
            f"数据工作区   : {self.base_dir}",
            f"文献库       : {self.literature_dir}",
            f"名单         : {self.roster_path}",
            f"分类标准原始 : {self.reference_raw_dir}",
            f"参照表       : {self.data_reference_dir}",
            f"输出目录     : {self.output_dir}",
            f"历史数据     : {self.history_dir}",
            f"时间窗口     : {self.window_start} ~ {self.window_end}",
            f"第一单位严格 : {self.strict_first_affil}    "
            f"日期粒度不足保留: {self.keep_imprecise_dates}",
        ]


_DATE_KEYS = ("window_start", "window_end")
_BOOL_KEYS = ("keep_imprecise_dates", "strict_first_affil")
_PATH_KEYS = ("base_dir", "literature_dir", "roster_path", "reference_raw_dir",
              "data_reference_dir", "output_dir", "history_dir")


def _to_date(v):
    if isinstance(v, str):
        y, m, d = v.split("-")
        return date(int(y), int(m), int(d))
    if hasattr(v, "year"):
        return date(v.year, v.month, v.day)
    return v


def load_config(config_path: Path | str | None = None,
                overrides: dict | None = None) -> Config:
    """加载配置：默认 config.yaml → 文件值 → overrides（CLI）逐层覆盖。"""
    cfg_dir = PROJECT_DIR
    cfg_path = Path(config_path) if config_path else PROJECT_DIR / "config.yaml"
    data: dict = {}
    if cfg_path.exists():
        cfg_dir = cfg_path.resolve().parent
        if yaml:
            data = yaml.safe_load(cfg_path.read_text(encoding="utf-8")) or {}

    kwargs: dict = {"config_dir": cfg_dir}
    for k in _PATH_KEYS:
        if k in data and data[k]:
            kwargs[k] = data[k]
    for k in _DATE_KEYS:
        if k in data and data[k]:
            kwargs[k] = _to_date(data[k])
    for k in _BOOL_KEYS:
        if k in data and data[k] is not None:
            kwargs[k] = bool(data[k])
    if "fuzzy_journal_threshold" in data and data["fuzzy_journal_threshold"]:
        kwargs["fuzzy_journal_threshold"] = float(data["fuzzy_journal_threshold"])

    for k, v in (overrides or {}).items():
        if v is None:
            continue
        if k in _PATH_KEYS:
            kwargs[k] = v
        elif k in _DATE_KEYS:
            kwargs[k] = _to_date(v)
        elif k in _BOOL_KEYS:
            kwargs[k] = bool(v)
        elif k == "fuzzy_journal_threshold":
            kwargs[k] = float(v)
    return Config(**kwargs)
