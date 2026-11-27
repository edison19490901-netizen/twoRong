# -*- coding: utf-8 -*-
"""
抓取「融资融券市场日度历史数据统计」全部 160 页，解析 xls / xlsx / pdf，
合并成 历史数据.json + 历史数据.csv。

- 原始文件缓存到 history_raw/（便于复查，可手动删除）
- 同一数据日期出现多个来源时，优先字段更完整、其次 xlsx > pdf(首行) > xls
- 缺失字段（2012-2015 年老格式没有部分指标）保留为空

用法:
  python fetch_history.py            # 全量抓取/解析（已缓存的原始文件不会重复下载）
  python fetch_history.py --pages 1-5
"""
import argparse
import csv
import hashlib
import io
import json
import os
import re
import sys
import time
import urllib.request
import warnings
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime

import xlrd
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel
from pypdf import PdfReader

warnings.filterwarnings("ignore", message="Workbook contains no default style.*")

BASE = "https://www.csdata.cn/cmsmc/cgfb/rzrqsj/rzrqsclssj/rzrqscmrsjtj/"
FIRST_URL = BASE + "index.html"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Referer": FIRST_URL,
    "Accept": "*/*",
}
HERE = os.path.dirname(os.path.abspath(__file__))
CACHE = os.path.join(HERE, "history_raw")
OUT_JSON = os.path.join(HERE, "历史数据.json")
OUT_CSV = os.path.join(HERE, "历史数据.csv")
MANIFEST = os.path.join(HERE, "历史数据_清单.json")

FIELDS = ["融资余额(亿)", "融券余额(亿)", "两融余额(亿)", "两融余额占A股流通市值比重",
          "融资买入额(亿)", "融券卖出额(亿)", "两融交易额(亿)", "两融交易额占A股交易额比重",
          "证券公司数量(家)", "营业部数量(家)", "个人投资者数量(万名)", "机构投资者数量(家)",
          "参与交易的投资者数量(名)", "有融资融券负债的投资者数量(名)", "可充抵保证金证券市值(亿元)",
          "担保资金(亿元)", "担保物总价值(亿元)", "平均维持担保比例"]

ITEM_RE = re.compile(r'<li><span>(\d{4}-\d{2}-\d{2})</span><a\s+([^>]+)>(.*?)</a>', re.S)
TOTAL_RE = re.compile(r'totalpage="(\d+)"')
NUMTOK = re.compile(r'^-?\d+(?:\.\d+)?%?$')
DATETOK = re.compile(r'^(\d{4})/(\d{1,2})/(\d{1,2})$')


def log(msg):
    print(msg, flush=True)


def http_get(url, timeout=40):
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def page_url(n):
    return BASE + ("index.html" if n == 1 else "5cb2feab-%d.html" % n)


def fetch_page(n, retries=5):
    for k in range(retries):
        try:
            return http_get(page_url(n)).decode("utf-8", "replace")
        except Exception:
            if k == retries - 1:
                raise
            time.sleep(0.8 * (k + 1))


def parse_items(html, page):
    out = []
    for m in ITEM_RE.finditer(html):
        d, attrs, text = m.groups()
        href = re.search(r'href="([^"]+)"', attrs)
        dl = re.search(r'download="([^"]*)"', attrs)
        title = re.search(r'title="([^"]*)"', attrs)
        if not href:
            continue
        h = href.group(1)
        ext = os.path.splitext(h)[1].lower().lstrip(".")
        out.append(dict(page=page, date=d, href=h, ext=ext,
                        download=dl.group(1) if dl else "",
                        title=title.group(1) if title else text.strip()))
    return out


# ---------- 解析 ----------

def parse_date_any(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        i = int(v)
        if 19000101 <= i <= 29991231:
            try:
                return date(i // 10000, (i // 100) % 100, i % 100)
            except ValueError:
                return None
        try:
            return from_excel(v).date()
        except Exception:
            return None
    if isinstance(v, str):
        s = v.strip()
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日", "%Y%m%d"):
            try:
                return datetime.strptime(s, fmt).date()
            except ValueError:
                pass
    return None


def num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v).strip().replace(",", "")
    if s in ("", "-", "—", "%"):
        return None
    pct = s.endswith("%")
    if pct:
        s = s[:-1].strip()
    try:
        x = float(s)
    except ValueError:
        return None
    return x / 100.0 if pct else x


def pct_field(v):
    x = num(v)
    if x is None:
        return None
    if isinstance(v, str) and v.strip().endswith("%"):
        return x
    if abs(x) > 1.0:
        return x / 100.0
    return x


def ratio_field(v):
    x = num(v)
    if x is None:
        return None
    if isinstance(v, str) and v.strip().endswith("%"):
        return x
    if abs(x) > 5.0:
        return x / 100.0
    return x


def fields_from_18(v):
    return [num(v[0]), num(v[1]), num(v[2]), pct_field(v[3]),
            num(v[4]), num(v[5]), num(v[6]), pct_field(v[7]),
            num(v[8]), num(v[9]), num(v[10]), num(v[11]),
            num(v[12]), num(v[13]), num(v[14]), num(v[15]),
            num(v[16]), ratio_field(v[17])]


def fields_old_wide(row):
    v = [num(x) for x in row]
    f = [None] * 18
    if len(v) < 19:
        return f
    f[0], f[1], f[2] = v[6], v[7], v[8]
    f[4], f[5], f[6] = v[1], v[3], v[5]
    if v[17] is not None and v[18] is not None:
        f[7] = (v[17] + v[18]) / 100.0
    f[8], f[9] = v[9], v[10]
    f[14], f[15] = v[14], v[15]
    if v[14] is not None and v[15] is not None:
        f[16] = v[14] + v[15]
    if v[16] is not None:
        f[17] = v[16] / 100.0
    return f


def parse_xls(path):
    wb = xlrd.open_workbook(path)
    ws = wb.sheet_by_index(0)
    title = str(ws.cell_value(0, 0)) if ws.nrows and ws.ncols else ""
    if "全市场" in title or (ws.nrows <= 5 and ws.ncols >= 18):
        d = parse_date_any(ws.cell_value(3, 0))
        row = [ws.cell_value(3, c) for c in range(ws.ncols)]
        return [(d, fields_old_wide(row), "xls_old")]
    d = parse_date_any(ws.cell_value(1, 3)) if ws.nrows > 1 and ws.ncols > 3 else None
    if d:
        vals = [ws.cell_value(r, 3) for r in range(2, 20)]
        return [(d, fields_from_18(vals), "xls_d")]
    d = parse_date_any(ws.cell_value(1, 2)) if ws.nrows > 1 and ws.ncols > 2 else None
    vals = [ws.cell_value(r, 2) for r in range(2, min(20, ws.nrows))]
    return [(d, fields_from_18(vals), "xls_c")]


def parse_xlsx(path):
    if path.lower().endswith(".xlsx_bak"):
        wb = load_workbook(io.BytesIO(open(path, "rb").read()), data_only=True)
    else:
        wb = load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    title = str(ws["A1"].value or "")
    if "全市场" in title:
        d = parse_date_any(ws.cell(row=4, column=1).value)
        row = [ws.cell(row=4, column=c).value for c in range(1, ws.max_column + 1)]
        wb.close()
        return [(d, fields_old_wide(row), "xlsx_old")]
    d = parse_date_any(ws["D2"].value)
    if d:
        vals = [ws.cell(row=r, column=4).value for r in range(3, 21)]
        wb.close()
        return [(d, fields_from_18(vals), "xlsx_d")]
    d = parse_date_any(ws["C2"].value)
    vals = [ws.cell(row=r, column=3).value for r in range(3, 21)]
    wb.close()
    return [(d, fields_from_18(vals), "xlsx_c")]


def parse_pdf(path):
    try:
        r = PdfReader(path)
        text = "\n".join((p.extract_text() or "") for p in r.pages)
    except Exception:
        return []
    toks = text.split()
    bydate = {}
    for i, t in enumerate(toks):
        m = DATETOK.match(t)
        if not m:
            continue
        try:
            d = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            continue
        vals = []
        j = i + 1
        while j < len(toks) and NUMTOK.match(toks[j]) and len(vals) < 20:
            vals.append(toks[j])
            j += 1
        if len(vals) == 8:
            bydate.setdefault(d, {})["t1"] = vals
        elif len(vals) in (14, 15, 16):
            bydate.setdefault(d, {})["t2"] = vals
    rows = []
    for d, e in sorted(bydate.items()):
        if "t1" not in e or "t2" not in e:
            continue
        t1 = [num(x) for x in e["t1"]]
        t2 = [num(x) for x in e["t2"]]
        f = [None] * 18
        f[0], f[1], f[2], f[3] = t1[4], t1[5], t1[6], t1[7]
        f[4], f[5], f[6], f[7] = t1[0], t1[1], t1[2], t1[3]
        n = len(t2)
        f[8], f[9] = t2[0], t2[1]
        if n == 16:
            f[10], f[11], f[12], f[13] = t2[2], t2[3], t2[4], t2[5]
            f[14] = sum(x for x in (t2[6], t2[8], t2[10]) if x is not None)
            f[15], f[16] = t2[12], t2[14]
            f[17] = None if t2[15] is None else t2[15] / 100.0
        elif n == 15:
            # 2015-07 ~ 2015-08：少了最后一列「平均维持担保比例」
            f[10], f[11], f[12], f[13] = t2[2], t2[3], t2[4], t2[5]
            f[14] = sum(x for x in (t2[6], t2[8], t2[10]) if x is not None)
            f[15], f[16] = t2[12], t2[14]
        elif n == 14:
            # 2015-05 ~ 2015-06：少了「有负债投资者数量」和最后两列
            per = t2[2]
            if per is not None and per > 100000:
                per = per / 10000.0
            f[10], f[11], f[12] = per, t2[3], t2[4]
            f[14] = sum(x for x in (t2[5], t2[7], t2[9]) if x is not None)
            f[15], f[16] = t2[11], t2[13]
        else:
            continue
        rows.append((d, f, "pdf"))
    return rows


def parse_file(path):
    ext = path.lower().rsplit(".", 1)[-1]
    if ext == "xls":
        return parse_xls(path)
    if ext in ("xlsx", "xlsx_bak"):
        return parse_xlsx(path)
    if ext == "pdf":
        return parse_pdf(path)
    return []


# ---------- 抓取 ----------

def cache_path(item):
    base = item["href"].rsplit("/", 1)[-1]
    base = re.sub(r"[^0-9A-Za-z_.\-]", "_", base)
    return os.path.join(CACHE, "%s_%s" % (item["date"], base))


def ensure_download(item):
    p = cache_path(item)
    if os.path.exists(p) and os.path.getsize(p) > 0:
        return p, "cached"
    url = item["href"]
    if url.startswith("/"):
        url = "https://www.csdata.cn" + url
    from urllib.parse import quote
    url = quote(url, safe=":/?&=#%")
    tmp = p + ".part"
    last = ""
    for k in range(3):
        try:
            data = http_get(url, timeout=60)
            if len(data) < 200:
                raise ValueError("文件过小 %d 字节" % len(data))
            ext = item["ext"]
            magic_ok = (ext == "pdf" and data.startswith(b"%PDF")) or \
                       (ext in ("xlsx", "xlsx_bak") and data.startswith(b"PK")) or \
                       (ext == "xls" and (data.startswith(b"\xd0\xcf\x11\xe0") or data.startswith(b"PK")))
            if not magic_ok:
                raise ValueError("文件头不符合 %s" % ext)
            with open(tmp, "wb") as f:
                f.write(data)
            os.replace(tmp, p)
            return p, "downloaded"
        except Exception as e:
            last = str(e)
            try:
                os.remove(tmp)
            except Exception:
                pass
            time.sleep(0.5 * (k + 1))
    raise RuntimeError(last)


def process_item(item):
    ext = item["ext"]
    if ext not in ("xls", "xlsx", "xlsx_bak", "pdf"):
        return dict(item, status="skipped", note="非数据格式")
    try:
        p, how = ensure_download(item)
        rows = parse_file(p)
        if not rows:
            return dict(item, status="parse_empty", size=os.path.getsize(p))
        out = []
        maxd = max(r[0] for r in rows if r[0])
        for d, f, src in rows:
            if d is None:
                continue
            out.append(dict(date=d.isoformat(), fields=f, source=src,
                            primary=(d == maxd), list_date=item["date"],
                            page=item["page"], title=item["title"],
                            href=item["href"]))
        return dict(item, status="ok", how=how, rows=out,
                    size=os.path.getsize(p))
    except Exception as e:
        return dict(item, status="error", error=str(e))


def score(cand):
    comp = sum(1 for x in cand["fields"] if x is not None)
    prio = {"xlsx_c": 60, "xlsx_d": 60, "xls_old": 20, "xls_d": 30}.get(cand["source"], 0)
    if cand["source"] == "pdf":
        prio = 50 if cand["primary"] else 40
    return comp * 100 + prio


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pages", help="页码范围，如 1-5 或 160")
    ap.add_argument("--workers", type=int, default=5)
    ap.add_argument("--items-json", help="直接使用已保存的列表 JSON（如 _hist_items.json），跳过列表页抓取")
    args = ap.parse_args()

    os.makedirs(CACHE, exist_ok=True)
    if args.items_json:
        with open(args.items_json, encoding="utf-8") as f:
            raw_items = json.load(f)
        total = 160
        items, seen = [], set()
        for it in raw_items:
            href = it.get("href", "")
            if not href or href in seen:
                continue
            seen.add(href)
            it = dict(it)
            it["ext"] = it.get("ext") or href.rsplit(".", 1)[-1].lower()
            it.setdefault("download", "")
            it.setdefault("title", "")
            items.append(it)
        for it in items:
            it.setdefault("page", 0)
        log("从 %s 载入 %d 条记录（跳过列表页抓取）" % (args.items_json, len(items)))
    else:
        first = fetch_page(1)
        m = TOTAL_RE.search(first)
        if not m:
            log("无法解析总页数")
            return 1
        total = int(m.group(1))
        pages = list(range(1, total + 1))
        if args.pages:
            if "-" in args.pages:
                a, b = args.pages.split("-", 1)
                pages = list(range(int(a), int(b) + 1))
            else:
                pages = [int(args.pages)]
        log("历史栏目共 %d 页，本次处理 %d 页" % (total, len(pages)))

        html_by_page = {1: first}
        todo = [n for n in pages if n != 1]
        if todo:
            with ThreadPoolExecutor(max_workers=min(3, args.workers)) as ex:
                futs = {ex.submit(fetch_page, n): n for n in todo}
                done = 0
                for fut in as_completed(futs):
                    n = futs[fut]
                    try:
                        html_by_page[n] = fut.result()
                    except Exception as e:
                        log("  第 %d 页失败：%s" % (n, e))
                    done += 1
                    if done % 20 == 0 or done == len(todo):
                        log("  列表页 %d/%d" % (done, len(todo)))

        items, seen = [], set()
        for n in sorted(html_by_page):
            for it in parse_items(html_by_page[n], n):
                key = it["href"]
                if key in seen:
                    continue
                seen.add(key)
                items.append(it)
    log("解析到 %d 条记录" % len(items))
    log("格式分布：%s" % dict(Counter(x["ext"] for x in items)))

    results = []
    started = time.time()
    with ThreadPoolExecutor(max_workers=args.workers) as ex:
        futs = {ex.submit(process_item, it): it for it in items}
        done = 0
        for fut in as_completed(futs):
            r = fut.result()
            results.append(r)
            done += 1
            if r["status"] == "error":
                log("  [失败] %s %s：%s" % (r["date"], r["href"].rsplit("/", 1)[-1], r.get("error")))
            if done % 100 == 0 or done == len(items):
                ok = sum(1 for x in results if x["status"] == "ok")
                log("  处理 %d/%d（成功 %d）" % (done, len(items), ok))

    candidates = defaultdict(list)
    skipped = []
    errors = []
    for r in results:
        if r["status"] == "ok":
            for row in r["rows"]:
                candidates[row["date"]].append(row)
        elif r["status"] == "skipped":
            skipped.append(dict(date=r["date"], ext=r["ext"], href=r["href"], title=r["title"]))
        else:
            errors.append(dict(date=r["date"], ext=r["ext"], href=r["href"],
                               status=r["status"], error=r.get("error"), title=r["title"]))

    best = {}
    for d, cs in candidates.items():
        # 2012-2013 老 xls 在周末/节假日也有占位行（融资余额为 0 或个位数），过滤掉
        cs = [c for c in cs
              if not (c["source"] == "xls_old"
                      and (c["fields"][0] is None or c["fields"][0] < 100))]
        if not cs:
            continue
        cs.sort(key=score, reverse=True)
        base = dict(cs[0])
        fields = list(base["fields"])
        # 用同一日期的其他来源补齐缺失字段（例如 PDF 缺少维保比例、老 xls 缺少投资者数量）
        for c in cs[1:]:
            for i, v in enumerate(c["fields"]):
                if fields[i] is None and v is not None:
                    fields[i] = v
        base["fields"] = fields
        best[d] = base
    rows = [best[d] for d in sorted(best)]
    log("解析出 %d 个数据日期（%s ~ %s）" % (len(rows), rows[0]["date"] if rows else "-",
                                          rows[-1]["date"] if rows else "-"))

    # 输出 JSON
    out = dict(
        generated=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        source=BASE,
        fields=FIELDS,
        date_count=len(rows),
        rows=[dict(date=r["date"], fields=r["fields"], source=r["source"],
                   list_date=r["list_date"], title=r["title"], href=r["href"]) for r in rows],
    )
    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)

    # 输出 CSV（Excel 可直接打开）
    with open(OUT_CSV, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["日期"] + FIELDS)
        for r in rows:
            vals = []
            for x in r["fields"]:
                vals.append("" if x is None else ("%g" % x))
            w.writerow([r["date"]] + vals)

    # 统计
    by_year = Counter(r["date"][:4] for r in rows)
    field_cover = [sum(1 for r in rows if r["fields"][i] is not None) for i in range(18)]
    manifest = dict(
        generated=out["generated"], source=BASE, total_pages=total,
        total_items=len(items), parsed_dates=len(rows),
        format_counts=dict(Counter(x["ext"] for x in items)),
        by_year=dict(sorted(by_year.items())),
        field_cover={FIELDS[i]: field_cover[i] for i in range(18)},
        errors=errors, skipped=skipped,
        items=[dict(date=r["date"], ext=r["ext"], href=r["href"], title=r["title"],
                    status=r["status"], size=r.get("size"), error=r.get("error"))
               for r in sorted(results, key=lambda x: (x["date"], x["page"]))],
    )
    with open(MANIFEST, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=1)

    log("-" * 60)
    log("按年份：" + ", ".join("%s:%d" % (y, by_year[y]) for y in sorted(by_year)))
    log("字段覆盖：" + ", ".join("%s:%d" % (FIELDS[i], field_cover[i]) for i in range(18)))
    log("失败 %d 条，跳过 %d 条" % (len(errors), len(skipped)))
    log("已生成：%s" % OUT_JSON)
    log("已生成：%s" % OUT_CSV)
    log("清单：%s" % MANIFEST)
    log("原始缓存：%s" % CACHE)
    log("用时 %.0f 秒" % (time.time() - started))
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
