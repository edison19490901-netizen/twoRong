# -*- coding: utf-8 -*-
"""
爬取中证数据「融资融券市场每日数据统计」全部历史列表，并把 xlsx 下载到 download/。
数据日期以列表日期为准，文件名统一为：融资融券市场每日数据统计_YYYY-MM-DD.xlsx。
已存在同日期数据的文件会跳过；下载后校验 C2 日期与 C3:C20 是否为数值。

用法:
  python fetch_csdata.py              # 抓全部分页
  python fetch_csdata.py --pages 1-5  # 只抓指定页（调试）
  python fetch_csdata.py --dry-run    # 只解析列表，不下载
"""
import argparse
import hashlib
import json
import os
import re
import sys
import time
import urllib.request
import warnings
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from urllib.parse import quote

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

warnings.filterwarnings("ignore", message="Workbook contains no default style.*")

BASE = "https://www.csdata.cn/cmsmc/cgfb/rzrqsj/rzrqscmrsjtj/"
PAGE_URL = BASE + "index.html"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Referer": PAGE_URL,
    "Accept": "*/*",
}
HERE = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_DIR = os.path.join(HERE, "download")
MANIFEST = os.path.join(HERE, "csdata_manifest.json")

ITEM_RE = re.compile(r'<li><span>(\d{4}-\d{2}-\d{2})</span><a\s+([^>]+)>(.*?)</a>', re.S)
TOTAL_RE = re.compile(r'totalpage="(\d+)"')


def log(msg):
    print(msg, flush=True)


def http_get(url, timeout=30):
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def page_url(n):
    return BASE + ("index.html" if n == 1 else "d2bb5c19-%d.html" % n)


def fetch_page(n, retries=3):
    for k in range(retries):
        try:
            raw = http_get(page_url(n))
            return raw.decode("utf-8", "replace")
        except Exception as e:
            if k == retries - 1:
                raise
            time.sleep(0.8 * (k + 1))


def parse_items(html, page):
    out = []
    for m in ITEM_RE.finditer(html):
        date, attrs, text = m.groups()
        href = re.search(r'href="([^"]+)"', attrs)
        dl = re.search(r'download="([^"]*)"', attrs)
        title = re.search(r'title="([^"]*)"', attrs)
        if not href:
            continue
        out.append(dict(
            page=page, date=date,
            url="https://www.csdata.cn" + href.group(1) if href.group(1).startswith("/") else href.group(1),
            download_name=dl.group(1) if dl else "",
            title=title.group(1) if title else text.strip(),
        ))
    return out


def parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        try:
            return from_excel(v).date()
        except Exception:
            return None
    if isinstance(v, str) and v.strip():
        s = v.strip()
        try:
            return datetime.strptime(s[:10], "%Y-%m-%d").date()
        except ValueError:
            try:
                return from_excel(float(s)).date()
            except Exception:
                return None
    return None


def existing_dates():
    """扫描 download 下已有 xlsx 的 C2 日期。"""
    dates = {}
    if not os.path.isdir(DOWNLOAD_DIR):
        return dates
    for f in os.listdir(DOWNLOAD_DIR):
        if not f.lower().endswith((".xlsx", ".xls")) or f.startswith("~$"):
            continue
        p = os.path.join(DOWNLOAD_DIR, f)
        try:
            wb = load_workbook(p, read_only=True, data_only=True)
            ws = wb[wb.sheetnames[0]]
            d = parse_date(ws["C2"].value)
            wb.close()
            if d:
                dates.setdefault(d.isoformat(), f)
        except Exception:
            pass
    return dates


def validate_file(path, expected_date):
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    c2 = parse_date(ws["C2"].value)
    vals = [ws.cell(row=r, column=3).value for r in range(3, 21)]
    wb.close()
    if c2 is None:
        return False, "C2 无有效日期", None
    if not all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in vals):
        return False, "C3:C20 不是数值", c2
    if c2.isoformat() != expected_date:
        return True, "C2=%s，与列表日期 %s 不一致" % (c2.isoformat(), expected_date), c2
    return True, "", c2


def download_one(item):
    """下载后按文件内 C2 的日期命名；同一列表日期下的多条记录也能各自落盘。"""
    date = item["date"]
    tmp = os.path.join(DOWNLOAD_DIR, ".tmp_%s.xlsx" %
                       hashlib.md5(item["url"].encode("utf-8")).hexdigest()[:12])
    last_err = ""
    for k in range(3):
        try:
            url = quote(item["url"], safe=":/?&=#%")
            data = http_get(url, timeout=45)
            if not data.startswith(b"PK"):
                raise ValueError("返回内容不是 xlsx（可能被拦截）")
            with open(tmp, "wb") as f:
                f.write(data)
            ok, note, c2 = validate_file(tmp, date)
            if not ok:
                raise ValueError(note)
            target = os.path.join(DOWNLOAD_DIR,
                                  "融资融券市场每日数据统计_%s.xlsx" % c2.isoformat())
            if os.path.exists(target):
                ok2, note2, c22 = validate_file(target, c2.isoformat())
                if ok2:
                    os.remove(tmp)
                    return dict(item, status="exists", saved=os.path.basename(target),
                                note=note2 or note, c2=c2.isoformat())
            os.replace(tmp, target)
            return dict(item, status="downloaded", saved=os.path.basename(target),
                        note=note, c2=c2.isoformat())
        except Exception as e:
            last_err = str(e)
            try:
                os.remove(tmp)
            except Exception:
                pass
            time.sleep(0.6 * (k + 1))
    return dict(item, status="failed", error=last_err)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pages", help="页码范围，如 1-5 或 43")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--workers", type=int, default=4)
    args = ap.parse_args()

    if not os.path.isdir(DOWNLOAD_DIR):
        os.makedirs(DOWNLOAD_DIR)

    first = fetch_page(1)
    m = TOTAL_RE.search(first)
    if not m:
        log("无法解析总页数，页面结构可能已变化。")
        return 1
    total_pages = int(m.group(1))
    pages = list(range(1, total_pages + 1))
    if args.pages:
        if "-" in args.pages:
            a, b = args.pages.split("-", 1)
            pages = list(range(int(a), int(b) + 1))
        else:
            pages = [int(args.pages)]
    log("列表共 %d 页，本次处理 %d 页" % (total_pages, len(pages)))

    html_by_page = {1: first}
    todo = [n for n in pages if n != 1]
    if todo:
        with ThreadPoolExecutor(max_workers=args.workers) as ex:
            futs = {ex.submit(fetch_page, n): n for n in todo}
            done = 0
            for fut in as_completed(futs):
                n = futs[fut]
                try:
                    html_by_page[n] = fut.result()
                except Exception as e:
                    log("  第 %d 页抓取失败：%s" % (n, e))
                done += 1
                if done % 10 == 0 or done == len(todo):
                    log("  列表页 %d/%d" % (done, len(todo)))

    items = []
    for n in sorted(html_by_page):
        items.extend(parse_items(html_by_page[n], n))
    # 同一列表日期可能对应多个数据日期（例如 2026-03-27 下同时有 03-26/03-27 两个文件）
    seen, unique_items = set(), []
    for it in items:
        key = (it["date"], it["url"])
        if key in seen:
            continue
        seen.add(key)
        unique_items.append(it)
    unique_items.sort(key=lambda x: (x["date"], x["page"]))
    date_counts = Counter(it["date"] for it in unique_items)
    dups = [it for it in unique_items if date_counts[it["date"]] > 1]
    log("解析到 %d 条，去重 URL 后 %d 条，覆盖 %d 个列表日期" %
        (len(items), len(unique_items), len(date_counts)))
    for d in sorted(date_counts):
        if date_counts[d] > 1:
            log("  列表日期 %s 下有 %d 条记录，将分别按 C2 日期保存" % (d, date_counts[d]))

    have = existing_dates()
    log("download 中已有 %d 个数据日期" % len(have))
    # 普通日期已存在则跳过；同一列表日期有多条时必须都校验，避免漏掉另一个数据日期
    pending = [it for it in unique_items
               if date_counts[it["date"]] > 1 or it["date"] not in have]
    log("需要校验/下载 %d 条" % len(pending))
    if args.dry_run:
        for it in pending[:10]:
            log("  %s  %s" % (it["date"], it["url"]))
        log("（dry-run，不下载）")
        return 0

    results = []
    started = time.time()
    with ThreadPoolExecutor(max_workers=args.workers) as ex:
        futs = {ex.submit(download_one, it): it for it in pending}
        done = 0
        for fut in as_completed(futs):
            r = fut.result()
            results.append(r)
            done += 1
            if r["status"] == "failed":
                log("  [失败] %s  %s" % (r["date"], r.get("error")))
            if done % 25 == 0 or done == len(pending):
                ok = sum(1 for x in results if x["status"] != "failed")
                log("  下载 %d/%d（成功 %d，失败 %d）" %
                    (done, len(pending), ok, done - ok))

    failed = [r for r in results if r["status"] == "failed"]
    downloaded = [r for r in results if r["status"] == "downloaded"]
    log("-" * 50)
    log("本次下载 %d 个，跳过已有 %d 个，失败 %d 个，用时 %.0f 秒" %
        (len(downloaded), len(pending) - len(downloaded) - len(failed),
         len(failed), time.time() - started))
    for r in failed:
        log("  失败 %s  %s" % (r["date"], r.get("error", "")))

    result_by_key = {(r["date"], r["url"]): r for r in results}
    complete = []
    for it in unique_items:
        key = (it["date"], it["url"])
        if key in result_by_key:
            complete.append(result_by_key[key])
        elif it["date"] in have:
            complete.append(dict(it, status="exists", saved=have[it["date"]]))
        else:
            complete.append(dict(it, status="missing"))

    present_dates = set(have)
    for r in results:
        if r.get("c2"):
            present_dates.add(r["c2"])
    dup_info = []
    for it in dups:
        rec = result_by_key.get((it["date"], it["url"]), {})
        dup_info.append(dict(date=it["date"], page=it["page"], url=it["url"],
                             download=it["download_name"], title=it["title"],
                             c2=rec.get("c2"), saved=rec.get("saved")))

    manifest = dict(
        generated=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        source=BASE,
        total_pages=total_pages,
        total_items=len(items),
        unique_dates=len(date_counts),
        data_dates=len(present_dates),
        present=sum(1 for x in complete if x["status"] in ("downloaded", "exists")),
        results=complete,
        duplicates=dup_info,
    )
    with open(MANIFEST, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
    log("清单已保存：" + MANIFEST)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
