# ISBN 转中图分类号查询（文津搜索版）

通过 ISBN 号查询国家图书馆「文津搜索」（`find.nlc.cn`），获取书名、作者、出版社、出版年、**中图分类号**与**主题词**，并可批量处理 Excel 中的 ISBN、将分类号聚合为体裁。

> **引用关系**：本项目受 [Hugo-Liz/ISBN-to-CLC-Query](https://github.com/Hugo-Liz/ISBN-to-CLC-Query) 启发，沿用其「ISBN → 国图中图分类号」的思路。由于国家图书馆旧版 OPAC（`opac.nlc.cn`）已停用，本项目改用新一代「文津搜索」系统（`find.nlc.cn`）**重新实现**了查询逻辑，并新增 ISBN 连字符化处理。

## 背景

- 原项目 `ISBN-to-CLC-Query` 查询的是国家图书馆旧版 OPAC（`opac.nlc.cn`），该服务现已无法访问。
- 国家图书馆新一代检索系统为「文津搜索」（`find.nlc.cn`），支持按 ISBN 检索，但要求 ISBN 为**连字符格式**（如 `978-7-300-08764-1`），纯 13 位数字查询不到。
- 本项目使用 `isbnlib` 自动完成 ISBN 连字符化，并直接调用文津搜索接口，从检索结果页取书名、从详情页取「中图分类」号。

## 功能

- ISBN-13 自动校验与连字符化（`isbnlib.mask`）。
- 查询文津搜索，返回书名、中图分类号、主题词。
- 批量查询 Excel 中的 ISBN 列，结果写回新列（`中图分类号`、`OPAC书名`、`主题词`）。
- `map_genre.py` 将中图分类号 + 主题词聚合为 9 类体裁。
- 断点续传：结果增量缓存到 `clc_query_results.jsonl`，中断后重跑自动跳过已完成，失败行自动重试。
- 限速：每次真实请求随机间隔 1.5～2.5 秒，降低触发访问限制的概率。

## 使用方法

```bash
pip install requests openpyxl isbnlib

# 1. 先小样（前 20 条）
python query_clc.py --excel 你的文件.xlsx --limit 20

# 2. 全量查询
python query_clc.py --excel 你的文件.xlsx

# 3. 聚合体裁（查询完成后）
python map_genre.py --excel 你的文件.xlsx
```

参数：

| 参数 | 默认 | 说明 |
|---|---|---|
| `--excel` | `毕业论文_书评语料采集.xlsx` | 输入 Excel 路径 |
| `--limit N` | 无 | 只查前 N 个 ISBN |
| `--isbn-col` | `ISBN` | ISBN 所在列名 |
| `--name-col` | `中文书名` | 书名所在列名（用于定位，不影响查询） |

默认在 Excel 中查找列名为 `ISBN` 的列，结果写回同表新增的 `中图分类号`、`OPAC书名`、`主题词` 三列；`map_genre.py` 再新增 `体裁` 列。

## 体裁分类

`map_genre.py` 依据中图分类号大类（首字母）将图书聚合为 9 类体裁；其中「文学」（I 类）进一步依据主题词区分纯文学与类型文学：

| 体裁 | 中图分类号大类 | 说明 |
|---|---|---|
| 文学·纯文学 | I | 小说、诗歌、散文等（主题词不含类型文学词） |
| 类型文学 | I | 科幻、推理、侦探、悬疑、奇幻、言情、武侠、惊悚等 |
| 历史·传记 | K | |
| 哲学·宗教 | B | |
| 政治·法律 | D、E、A | 含军事、马克思主义 |
| 经济·管理 | F | |
| 社会·文化·教育 | C、G、H | 含语言 |
| 自然科学·技术·医学 | N–X | 数理化、生物、医药、工业技术等 |
| 艺术 | J | |

类型文学关键词与映射规则可在 `map_genre.py` 顶部的 `GENRE_MAP` 和 `TYPE_FICTION_KEYWORDS` 中调整。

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
