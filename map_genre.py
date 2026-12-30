# -*- coding: utf-8 -*-
"""
把中图分类号（+ 主题词）聚合为 9 类体裁，写回作品信息表新增「体裁」列。

分类规则：
- I 类（文学）：若主题词含类型文学关键词 → 「类型文学」；否则 → 「文学·纯文学」
- 其余大类按 GENRE_MAP 映射
用法：python -u map_genre.py [--excel 文件.xlsx]
"""
import argparse
from collections import Counter
import openpyxl

# 大类 → 体裁（首字母）
GENRE_MAP = {
    'K': '历史·传记',
    'B': '哲学·宗教',
    'D': '政治·法律',
    'E': '政治·法律',  # 军事
    'A': '政治·法律',  # 马克思主义
    'F': '经济·管理',
    'C': '社会·文化·教育',
    'G': '社会·文化·教育',
    'H': '社会·文化·教育',  # 语言
    'J': '艺术',
    'N': '自然科学·技术·医学',
    'O': '自然科学·技术·医学',
    'P': '自然科学·技术·医学',
    'Q': '自然科学·技术·医学',
    'R': '自然科学·技术·医学',
    'S': '自然科学·技术·医学',
    'T': '自然科学·技术·医学',
    'U': '自然科学·技术·医学',
    'V': '自然科学·技术·医学',
    'X': '自然科学·技术·医学',
    'Z': '其他',
}

# 类型文学关键词（用于从 I 类里识别科幻/推理等）
TYPE_FICTION_KEYWORDS = [
    '科幻', '科学幻想', '推理', '侦探', '悬疑', '奇幻', '魔幻', '玄幻', '架空',
    '言情', '爱情', '武侠', '江湖', '惊悚', '恐怖', '灵异', '穿越', '冒险', '探险', '哥特',
]


def assign_genre(clc, subject=""):
    if not clc:
        return "未分类"
    first = clc[0].upper()
    if first == 'I':
        subj = subject or ""
        if any(kw in subj for kw in TYPE_FICTION_KEYWORDS):
            return "类型文学"
        return "文学·纯文学"
    return GENRE_MAP.get(first, "其他")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--excel", default="毕业论文_书评语料采集.xlsx", help="输入 Excel 路径")
    args = ap.parse_args()

    wb = openpyxl.load_workbook(args.excel)
    ws = wb["作品信息表"] if "作品信息表" in wb.sheetnames else wb.active
    m = {ws.cell(1, j).value: j for j in range(1, ws.max_column + 1)}
    clc_col = m.get("中图分类号")
    subj_col = m.get("主题词")
    if clc_col is None:
        print("错误：找不到「中图分类号」列，请先运行 query_clc.py", flush=True)
        return

    genre_col = m.get("体裁")
    if genre_col is None:
        genre_col = ws.max_column + 1
        ws.cell(1, genre_col).value = "体裁"

    dist = Counter()
    for r in ws.iter_rows(min_row=2, values_only=False):
        clc = r[clc_col - 1].value
        subj = r[subj_col - 1].value if subj_col else ""
        genre = assign_genre(str(clc).strip() if clc not in (None, "") else "", str(subj or ""))
        r[genre_col - 1].value = genre
        dist[genre] += 1

    wb.save(args.excel)
    wb.close()
    print("体裁分布：")
    for g, n in dist.most_common():
        print(f"  {g}: {n}")


if __name__ == "__main__":
    main()
