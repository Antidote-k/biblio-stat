# 论文核验工作台（biblio-stat）

图书馆年度学术成果统计自动化流水线的桌面工具：文献汇总 → 时间窗筛选 → 去重 → 人员匹配标注 → 期刊定级 → 统计产出。提供 Windows 单文件桌面应用（内置表格编辑器，离线运行），亦可作为 Python 包在命令行使用。

> **开源说明（重要）**：本仓库只包含**代码**。人员名单（`roster.csv`）与五份期刊定级参照（`data_reference/*.xlsx`）涉及个人信息与数据许可，**不随仓库分发**，由使用者自行准备后放入对应位置。详见 [data_reference/README.md](data_reference/README.md)。

## 功能

- 任意命名的输入 Excel 放在工程文件夹第一层，程序按字段自动识别（Web of Science / Scopus 导出格式）
- 发表时间窗过滤（可保留年/月粒度记录并生成补充时间表）
- DOI 规范化去重、题名模糊去重
- 人员匹配：姓名 / 姓拼音 / 全拼音多策略，按第一作者第一署名单位口径（可切换）
- 期刊定级：严格刊名匹配 + 指纹校验，参照更新后受影响步骤提示重算
- 统计产出：按学院 / 定级 / 时间多维汇总，输出标准表头 Excel
- 内置表格编辑器与分步核验工作流（暂存、审批、状态跟踪）

## 快速开始

```bash
pip install -r requirements.txt
python main.py            # 桌面界面
python -m auto_retrieve --help   # 命令行入口
```

日常使用可直接运行 `run.bat`（存在 `dist/biblio-stat.exe` 时启动 exe，否则回退源码）。

### 准备数据（首次使用必读）

1. **人员名单**：把名单 Excel 转存为 `auto_retrieve/assets/roster.csv`（表头：`姓名,校机构`；可参考 [`roster.template.csv`](auto_retrieve/assets/roster.template.csv)）。缺少该文件时程序回退到示例模板，可先体验界面。
2. **定级参照**：将五份参照 Excel 放入 `data_reference/`（清单见 [data_reference/README.md](data_reference/README.md)）。也可把原始目录文件放入工作区 `分类标准参照/` 后运行 `python -m auto_retrieve build-ref` 生成。
3. 新建任务时选择工程文件夹，窗口期与口径可在 `config.yaml` 或界面中调整。

## 运行测试

```bash
pytest tests
```

测试使用合成数据；依赖五份参照的用例在 `data_reference/` 缺少文件时自动跳过（`tests/conftest.py`），放入参照后自动全量执行。桌面流用例需要带 tkinter 的 Python 环境。

## 构建 Windows 单文件 exe

```bash
pip install pyinstaller
python build_exe.py       # 需要 roster.csv 与五份参照齐备，产物在 dist/
```

构建配置见 `build_exe.py`（PyInstaller onefile + windowed，内嵌 assets 与 data_reference）。

## 仓库结构

| 路径 | 说明 |
|---|---|
| `auto_retrieve/` | 核心流水线与桌面界面（PySide/Tkinter 自绘） |
| `auto_retrieve/refbuild/` | 定级参照生成解析器（CCF / 北大核心 / 卓越计划） |
| `build_reference/` | 参照目录批量构建脚本 |
| `tests/` | pytest 用例（合成数据） |
| `docs/分步核验使用说明.md` | 桌面操作与输入要求 |
| `data_reference/` | 参照文件放置位置（文件不入库） |

## 许可与声明

- 代码以 [MIT](LICENSE) 许可开源。
- 人员名单、期刊定级参照文件不属于本仓库分发明；`cas_partition.xlsx`（中科院分区表）为授权数据，请自行获取许可。
- 请遵守所在机构的统计数据使用规范。
