# -*- coding: utf-8 -*-
"""PyInstaller 打包入口（绝对导入，避免 __main__ 相对导入在冻结环境中失效）。"""
import sys

from auto_retrieve.desktop import launch

if __name__ == "__main__":
    sys.exit(launch())
