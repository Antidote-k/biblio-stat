# -*- coding: utf-8 -*-
"""构建离线单文件 Windows 应用，包含人员匹配名录和期刊定级参照。"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent


def main() -> int:
    try:
        import PyInstaller  # noqa: F401
    except ImportError:
        print("未安装 PyInstaller，正在安装……")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller>=6.0"])
    from auto_retrieve.workflow import REFS, reference_paths
    roster, refs = reference_paths()
    if not roster.is_file() or not all((refs/name).is_file() for name in REFS):
        raise RuntimeError("构建缺少内置核验资源。")
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--onefile", "--windowed",
        "--icon", str(ROOT / "auto_retrieve/assets/workbench.ico"),
        "--add-data", str(ROOT / "auto_retrieve/assets") + ";auto_retrieve/assets",
        "--add-data", str(ROOT / "data_reference") + ";data_reference",
        "--name", "biblio-stat",
        "--paths", str(ROOT),
        "--collect-all", "pypinyin",
        "--hidden-import", "auto_retrieve.refbuild",
        "--hidden-import", "python_calamine",
        "--hidden-import", "xlrd",
        "--distpath", str(ROOT / "dist"),
        "--workpath", str(ROOT / "build" / "pyinstaller"),
        "--specpath", str(ROOT / "build"),
        str(ROOT / "exe_entry.py"),
    ]
    # 旧PyInstaller与新版setuptools组合下，pkg_resources依赖的jaraco位于_vendor。
    # 显式提供分析路径并收集文本资源，防止冻结程序启动时缺模块。
    import importlib.util
    setuptools_spec = importlib.util.find_spec("setuptools")
    if setuptools_spec and setuptools_spec.origin:
        vendor = Path(setuptools_spec.origin).parent / "_vendor"
        if vendor.is_dir():
            cmd[3:3] = ["--paths", str(vendor), "--hidden-import", "jaraco.text"]
            text_resource = vendor / "jaraco" / "text" / "Lorem ipsum.txt"
            if text_resource.is_file():
                cmd[3:3] = ["--add-data", str(text_resource) + ";jaraco/text"]
    # Pandas 的可选科学计算/交互依赖不用于本项目，避免把开发机的大型工具链打包进去。
    for module in ("torch", "torchvision", "torchaudio", "tensorflow", "scipy", "matplotlib",
                   "IPython", "pytest", "numba", "llvmlite", "pyarrow", "sympy", "sklearn", "pygame",
                   "PyQt5", "PyQt6", "PySide2", "PySide6", "sqlalchemy", "fsspec"):
        cmd[3:3] = ["--exclude-module", module]
    print("执行:", " ".join(cmd))
    rc = subprocess.call(cmd)
    if rc == 0:
        exe = ROOT / "dist" / ("biblio-stat.exe" if sys.platform == "win32" else "biblio-stat")
        print(f"打包完成: {exe}")
        print("分发时只需复制该 EXE；新工程使用内置名单和五份定级参照。")
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
