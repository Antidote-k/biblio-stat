# data_reference — 期刊定级参照（不入库）

本目录存放五份定级参照 Excel，**出于数据许可与隐私考虑不随仓库分发**，请自行准备：

| 文件 | 内容 | 来源 |
|---|---|---|
| `ccf_catalog.xlsx` | CCF 推荐会议/期刊目录 | 中国计算机学会公开目录 |
| `pkucore_journals.xlsx` | 北大核心期刊目录 | 《中文核心期刊要目总览》 |
| `ei_chinese_journals.xlsx` | EI 收录中文期刊目录 | 公开列表整理 |
| `excellence_journals.xlsx` | 卓越计划期刊目录 | 公开列表整理 |
| `cas_partition.xlsx` | 中科院期刊分区表 | 中科院文献情报中心（授权使用） |

生成方式：将原始目录文件放入工作区 `分类标准参照/`，运行
`python -m auto_retrieve build-ref`（解析脚本见 `build_reference/`）。

`python build_exe.py` 构建单文件 exe 前，本目录必须齐备上述五份文件，
`auto_retrieve/assets/roster.csv`（人员名单）同理——缺失时构建会明确报错。
