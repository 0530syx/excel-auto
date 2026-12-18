# Excel 批量自动化工具 (excel-auto)

一键完成 Excel 合并、清洗、统计报表的办公自动化工具。命令行 + 图形界面双入口，非技术人员也能直接上手。适用于月度报表合并、多门店/多部门数据汇总、销售数据清洗统计等高频场景。

## 功能特性

- ✅ **合并**：多个 Excel 一键合并（列自动并集，异构表也能合），自动标注来源文件
- ✅ **清洗**：去重（整行或按指定列）、删除空行空列、列名规范化、文本数字自动转数值
- ✅ **报表**：按任意列分组，sum / mean / count / max / min 聚合，一键生成汇总表
- ✅ **图形界面**：tkinter 原生 GUI（Python 自带，零额外依赖），点选文件即可处理
- ✅ 全中文命令行输出，结果一目了然

## 快速开始

```bash
pip install -r requirements.txt

# 生成 3 份带脏数据的演示销售表（含重复行、空行、类型混杂）
python make_demo_data.py

# 合并 demo_data 下所有 xlsx
python excel_auto.py merge --input-dir ./demo_data --output merged.xlsx

# 清洗：按"订单号"去重、删空行、类型规范化
python excel_auto.py clean --input merged.xlsx --output cleaned.xlsx --dedup-on 订单号

# 报表：按"地区"汇总销售额与订单数
python excel_auto.py report --input cleaned.xlsx --group-by 地区 \
    --agg 销售额:sum --agg 订单数:sum --output report.xlsx
```

不想敲命令行？直接开 GUI：

```bash
python gui.py
```

## 命令一览

| 命令 | 参数 | 说明 |
|---|---|---|
| `merge` | `--input-dir` 目录, `--output` 文件, `--sheet` 表名, `--pattern` 匹配 | 合并目录下所有 Excel |
| `clean` | `--input`, `--output`, `--dedup-on 列名` | 清洗（去重/空行/类型） |
| `report` | `--input`, `--output`, `--group-by 列`, `--agg 列:操作` | 分组统计报表 |

`--agg` 支持的操作：`sum`（求和）、`mean`（均值）、`count`（计数）、`max`、`min`，可多次传入聚合多列。

## 运行效果

```
合并完成: 3 个文件 -> merged.xlsx (14 行 x 6 列)
清洗完成: 14 行 -> 12 行 -> cleaned.xlsx
报表生成: 8 组 -> report.xlsx
    地区    销售额    订单数
   上海   2700.5       8
   南京   2300.0       4
   杭州    800.0       2
   ...
```

## 项目结构

```
excel_auto/
├── excel_auto.py        # CLI 主程序（merge / clean / report）
├── gui.py               # tkinter 图形界面
├── make_demo_data.py    # 生成演示数据（含脏数据）
├── requirements.txt
└── demo_data/           # 演示数据目录（运行时生成）
```

## 适用场景

- 财务月底合并各分公司/门店报表
- 运营整理多渠道导出的数据（去重、统一格式）
- 按地区/品类/时间片生成统计报表
- 非程序员同事的日常 Excel 重复劳动替代