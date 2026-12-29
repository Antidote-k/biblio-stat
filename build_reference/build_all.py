# -*- coding: utf-8 -*-
"""[已迁移] 参照表构建入口（兼容转发）。

统一入口：python -m auto_retrieve build-ref
"""
import sys

from auto_retrieve.cli import main

if __name__ == "__main__":
    sys.exit(main(["build-ref"] + sys.argv[1:]))
