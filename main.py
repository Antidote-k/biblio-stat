# -*- coding: utf-8 -*-
"""兼容入口：无参数进入分步向导；子命令等价于 python -m auto_retrieve。"""
import sys

from auto_retrieve.cli import main

if __name__ == "__main__":
    argv = sys.argv[1:]
    if not argv:
        argv = []
    elif argv[0].startswith("-"):
        argv = ["run"] + argv
    sys.exit(main(argv))
