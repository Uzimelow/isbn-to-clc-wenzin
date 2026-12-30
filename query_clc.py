# -*- coding: utf-8 -*-
"""
通过 ISBN 查询国家图书馆「文津搜索」(find.nlc.cn)，获取书名 + 中图分类号。

灵感来源：Hugo-Liz/ISBN-to-CLC-Query（https://github.com/Hugo-Liz/ISBN-to-CLC-Query）
原项目查询旧版 OPAC（opac.nlc.cn），该服务已停用；本项目改用文津搜索重新实现。

流程：
  1. ISBN 转连字符格式（isbnlib.mask）
  2. POST /search/ajaxSearch 检索（actualQuery=identifer:(连字符ISBN)）
  3. 解析结果 → 书名、docid、dataSource
  4. GET /search/showDocDetails 详情 → 解析「中图分类」号
  5. 结果写回 Excel 新列，并增量缓存到 clc_query_results.jsonl（断点续传）

用法：
  python query_clc.py --excel 文件.xlsx [--limit N] [--isbn-col ISBN] [--name-col 中文书名]
"""
import os, re, json, time, random, argparse
import openpyxl
import requests
import isbnlib

BASE = "http://find.nlc.cn"
CACHE_JSONL = "clc_query_results.jsonl"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
SLEEP_MIN, SLEEP_MAX = 1.5, 2.5


def log(msg):
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


def pause():
    time.sleep(random.uniform(SLEEP_MIN, SLEEP_MAX))


def make_session():
    s = requests.Session()
    s.headers.update({"User-Agent": UA, "Accept-Language": "zh-CN,zh;q=0.9"})
    s.trust_env = False  # 国图直连，不继承系统代理
    s.get(BASE + "/", timeout=20)
    return s


def hyphenate(isbn):
    try:
        return isbnlib.mask(isbn.strip())
    except Exception:
        return None


def search_isbn(session, isbn_hyphen):
    """返回 (title, docid, datasource) 或 None。"""
    data = {
        "query": isbn_hyphen,
        "secQuery": "",
        "actualQuery": f"identifer:({isbn_hyphen})",
        "searchType": "2",
        "docType": "全部",
        "targetFieldLog": "ISBN",
        "orginQuery": "",
    }
    r = session.post(BASE + "/search/ajaxSearch", data=data, timeout=30)
    t = r.text
    if "抱歉,没有找到相关的结果" in t or 'resultCount = "0"' in t:
        return None
    docid = re.search(r"data-docid='([^']+)'", t)
    datasource = re.search(r"data-sourceen='([^']+)'", t)
    title = re.search(r'class="book_name">\s*<a[^>]*>\s*(.*?)\s*</a>', t, re.S)
    if not (docid and datasource):
        return None
    return (title.group(1).strip() if title else "", docid.group(1), datasource.group(1))


def get_detail(session, docid, datasource, query):
    """返回 (中图分类号, 主题词)。"""
    url = f"{BASE}/search/showDocDetails?docId={docid}&dataSource={datasource}&query={query}"
    r = session.get(url, timeout=30)
    t = r.text
    clc_m = re.search(r'中图分类.*?([A-Z][A-Z0-9.]{2,})', t, re.S)
    clc = clc_m.group(1) if clc_m else ""
    subj_m = re.search(r'关键词\s*：\s*</span>\s*<span[^>]*class="book_type">\s*(.*?)\s*</span>', t, re.S)
    subj = subj_m.group(1).strip() if subj_m else ""
    return clc, subj


def query_isbn(session, isbn):
    """返回 dict: {status, title, clc, error}。status ∈ ok/not_found/error/invalid_isbn。"""
    isbn_hyphen = hyphenate(isbn)
    if not isbn_hyphen:
        return {"status": "invalid_isbn", "title": "", "clc": "", "error": "ISBN连字符化失败"}
    pause()
    try:
        res = search_isbn(session, isbn_hyphen)
    except Exception as e:
        return {"status": "error", "title": "", "clc": "", "error": f"检索失败:{type(e).__name__}"}
    if not res:
        return {"status": "not_found", "title": "", "clc": "", "error": "文津搜索未收录"}
    title, docid, datasource = res
    pause()
    try:
        clc, subj = get_detail(session, docid, datasource, isbn_hyphen)
    except Exception:
        clc, subj = "", ""
    return {"status": "ok", "title": title, "clc": clc, "subject": subj, "error": ""}


def load_done():
    done = {}
    if os.path.exists(CACHE_JSONL):
        with open(CACHE_JSONL, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line:
                    try:
                        o = json.loads(line)
                        if o.get("status") in ("ok", "not_found"):
                            done[o["isbn"]] = o
                    except Exception:
                        pass
    return done


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--excel", default="毕业论文_书评语料采集.xlsx", help="输入 Excel 路径")
    ap.add_argument("--limit", type=int, default=None, help="只查前 N 条")
    ap.add_argument("--isbn-col", default="ISBN", help="ISBN 所在列名")
    ap.add_argument("--name-col", default="中文书名", help="书名所在列名")
    args = ap.parse_args()

    wb = openpyxl.load_workbook(args.excel)
    ws = wb["作品信息表"] if "作品信息表" in wb.sheetnames else wb.active
    m = {ws.cell(1, j).value: j for j in range(1, ws.max_column + 1)}
    if args.isbn_col not in m:
        print(f"错误：找不到列「{args.isbn_col}」，现有列：{list(m)}", flush=True)
        return
    isbn_col = m[args.isbn_col]

    # 确认/新增结果列
    clc_col = m.get("中图分类号")
    opac_col = m.get("OPAC书名")
    subj_col = m.get("主题词")
    if clc_col is None:
        clc_col = ws.max_column + 1
        ws.cell(1, clc_col).value = "中图分类号"
    if opac_col is None:
        opac_col = ws.max_column + 1
        ws.cell(1, opac_col).value = "OPAC书名"
    if subj_col is None:
        subj_col = ws.max_column + 1
        ws.cell(1, subj_col).value = "主题词"

    rows = []
    for r in ws.iter_rows(min_row=2, values_only=False):
        isbn = r[isbn_col - 1].value
        if isbn in (None, ""):
            continue
        rows.append((r[0].row, str(isbn).strip()))

    done = load_done()
    todo = [r for r in rows if r[1] not in done]
    done_count = len(rows) - len(todo)
    if args.limit is not None:
        todo = todo[:args.limit]
    log(f"共 {len(rows)} 个 ISBN，已完成 {done_count}，本次查 {len(todo)} 个")

    session = make_session()
    ok = not_found = err = 0
    for i, (row_idx, isbn) in enumerate(todo, 1):
        result = query_isbn(session, isbn)
        result["row"] = row_idx
        if result["status"] == "ok":
            ok += 1
        elif result["status"] == "not_found":
            not_found += 1
        else:
            err += 1
        with open(CACHE_JSONL, "a", encoding="utf-8") as f:
            f.write(json.dumps(result, ensure_ascii=False) + "\n")
        ws.cell(row_idx, clc_col).value = result["clc"] or None
        ws.cell(row_idx, opac_col).value = result["title"] or None
        ws.cell(row_idx, subj_col).value = result.get("subject") or None
        if i % 20 == 0:
            wb.save(args.excel)
            log(f"  进度 {i}/{len(todo)} | 成功 {ok} 未收录 {not_found} 失败 {err}")

    wb.save(args.excel)
    wb.close()
    log(f"完成：成功 {ok}，未收录 {not_found}，失败 {err}")


if __name__ == "__main__":
    main()
