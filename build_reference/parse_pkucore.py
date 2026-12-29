# -*- coding: utf-8 -*-
"""[已迁移] 本模块已并入 auto_retrieve.refbuild.pkucore，此文件仅为兼容转发。

统一入口：python -m auto_retrieve build-ref
"""
from auto_retrieve.refbuild.pkucore import *  # noqa: F401,F403

if __name__ == "__main__":
    print("本脚本已并入主程序。请运行: python -m auto_retrieve build-ref")
