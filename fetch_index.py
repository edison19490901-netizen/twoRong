# -*- coding: utf-8 -*-
"""
更新沪深300 / 上证50 指数日线缓存（东方财富公开行情，仅用标准库）。

用法:
    python fetch_index.py [输出 CSV 路径]

默认输出到脚本同目录的「指数数据.csv」，列: date,hs300,sz50。
抓取失败时保留已有缓存并以非 0 退出码结束；看板会用本地缓存继续渲染。
"""
import csv
import json
import os
import sys
import urllib.request

BASE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUT = os.path.join(BASE, "指数数据.csv")
COLUMNS = ["hs300", "sz50"]
SOURCES = [
    ("hs300", "1.000300", "沪深300"),
    ("sz50", "1.000016", "上证50"),
]
URL = ("https://push2his.eastmoney.com/api/qt/stock/kline/get"
       "?secid={secid}&fields1=f1,f2,f3,f4,f5,f6"
       "&fields2=f51,f52,f53,f54,f55,f56,f57,f58"
       "&klt=101&fqt=1&beg=20120101&end=20500101")
HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) "
                   "Chrome/120.0 Safari/537.36"),
    "Referer": "https://quote.eastmoney.com/",
}


def fetch(secid):
    """返回 {YYYY-MM-DD: 收盘价}。"""
    req = urllib.request.Request(URL.format(secid=secid), headers=HEADERS)
    with urllib.request.urlopen(req, timeout=30) as resp:
        raw = resp.read().decode("utf-8", "replace")
    payload = json.loads(raw)
    data = payload.get("data") or {}
    out = {}
    for line in data.get("klines") or []:
        parts = line.split(",")
        if len(parts) < 3:
            continue
        try:
            out[parts[0]] = float(parts[2])   # f51 日期, f53 收盘
        except ValueError:
            continue
    return out


def load(path):
    rows = {}
    if not os.path.exists(path):
        return rows
    with open(path, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            d = (row.get("date") or "").strip()
            if not d:
                continue
            vals = {}
            for col in COLUMNS:
                try:
                    vals[col] = float(row[col]) if row.get(col) not in (None, "") else None
                except ValueError:
                    vals[col] = None
            rows[d] = vals
    return rows


def save(path, rows):
    folder = os.path.dirname(os.path.abspath(path))
    if folder:
        os.makedirs(folder, exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["date"] + COLUMNS)
        for d in sorted(rows):
            vals = rows[d]
            w.writerow([d] + ["" if vals.get(c) is None else ("%.2f" % vals[c])
                              for c in COLUMNS])
    os.replace(tmp, path)


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_OUT
    rows = load(out)
    ok = 0
    for key, secid, name in SOURCES:
        try:
            series = fetch(secid)
        except Exception as e:
            print("  [X] %s 抓取失败：%s" % (name, e), flush=True)
            continue
        if not series:
            print("  [X] %s 返回为空" % name, flush=True)
            continue
        for d, v in series.items():
            rows.setdefault(d, {})[key] = v
        ok += 1
        ds = sorted(series)
        print("  [OK] %s %d 条（%s ~ %s）" % (name, len(series), ds[0], ds[-1]),
              flush=True)
    if ok == 0:
        print("指数缓存未更新，继续使用：%s" % out, flush=True)
        return 1
    save(out, rows)
    ds = sorted(d for d in rows if all(rows[d].get(c) is not None for c in COLUMNS))
    if ds:
        last = ds[-1]
        print("指数缓存已写入：%s（%d 个交易日，最新 %s）"
              % (out, len(ds), last), flush=True)
        print("  沪深300 %.2f · 上证50 %.2f"
              % (rows[last]["hs300"], rows[last]["sz50"]), flush=True)
    else:
        print("指数缓存已写入：%s" % out, flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
