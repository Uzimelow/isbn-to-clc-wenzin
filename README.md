# ISBN 转中图分类号查询（文津搜索版）

通过 ISBN 号查询国家图书馆「文津搜索」（`find.nlc.cn`），获取书名、作者、出版社、出版年与**中图分类号**，并可批量处理 Excel 中的 ISBN。

> **引用关系**：本项目受 [Hugo-Liz/ISBN-to-CLC-Query](https://github.com/Hugo-Liz/ISBN-to-CLC-Query) 启发，沿用其「ISBN → 国图中图分类号」的思路。由于国家图书馆旧版 OPAC（`opac.nlc.cn`）已停用，本项目改用新一代「文津搜索」系统（`find.nlc.cn`）**重新实现**了查询逻辑，并新增 ISBN 连字符化处理。

## 背景

- 原项目 `ISBN-to-CLC-Query` 查询的是国家图书馆旧版 OPAC（`opac.nlc.cn`），该服务现已无法访问。
- 国家图书馆新一代检索系统为「文津搜索」（`find.nlc.cn`），支持按 ISBN 检索，但要求 ISBN 为**连字符格式**（如 `978-7-300-08764-1`），纯 13 位数字查询不到。
- 本项目使用 `isbnlib` 自动完成 ISBN 连字符化，并直接调用文津搜索接口，从检索结果页取书名、从详情页取「中图分类」号。

## 功能

- ISBN-13 自动校验与连字符化（`isbnlib.mask`）。
- 查询文津搜索，返回书名、中图分类号。
- 批量查询 Excel 中的 ISBN 列，结果写回新列（`中图分类号`、`OPAC书名`）。
- 断点续传：结果增量缓存到 `clc_query_results.jsonl`，中断后重跑自动跳过已完成，失败行自动重试。
- 限速：每次真实请求随机间隔 1.5～2.5 秒，降低触发访问限制的概率。

## 使用方法

```bash
pip install requests openpyxl isbnlib

# 先小样（前 20 条）
python query_clc.py --excel 你的文件.xlsx --limit 20

# 全量
python query_clc.py --excel 你的文件.xlsx
```

参数：

| 参数 | 默认 | 说明 |
|---|---|---|
| `--excel` | `毕业论文_书评语料采集.xlsx` | 输入 Excel 路径 |
| `--limit N` | 无 | 只查前 N 个 ISBN |
| `--isbn-col` | `ISBN` | ISBN 所在列名 |
| `--name-col` | `中文书名` | 书名所在列名（用于定位，不影响查询） |

默认在 Excel 中查找列名为 `ISBN` 的列，结果写回同表新增的 `中图分类号`、`OPAC书名` 两列。

## 依赖

- Python 3.8+
- `requests`
- `openpyxl`
- `isbnlib`

## 引用关系

- 思路来源：[Hugo-Liz/ISBN-to-CLC-Query](https://github.com/Hugo-Liz/ISBN-to-CLC-Query)（通过 ISBN 查询国家图书馆，获取中图分类号）。
- 本项目针对国图 OPAC 停用的情况，改用「文津搜索」接口重新实现，查询逻辑与解析方式与原项目不同。
- 原项目未声明许可证；本项目代码为独立重写，按 MIT 许可证发布。

## 许可证

[MIT](LICENSE)
