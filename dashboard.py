# -*- coding: utf-8 -*-
"""
把模板「原始数据」表渲染成自包含的 HTML 看板。
用法: python dashboard.py [模板路径] [输出 HTML]
"""
import bisect
import csv
import html
import json
import math
import os
import sys
from collections import deque
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

SHEET = "原始数据"
FIRST_ROW, LAST_ROW = 3, 4000
N_FIELDS = 18
DASHBOARD_NAME = "两融每日体检看板.html"
INDEX_FILE = "指数数据.csv"
DYN_WINDOW = 750          # 动态阈值窗口：约 3 年交易日
DYN_MIN = 250             # 至少积累约 1 年才显示动态分位
DEFAULT_THRESHOLD_MODE = "dynamic"   # fixed / dynamic

WEEKDAY = "一二三四五六日"

FIELD_NAMES = [
    "融资余额(亿)", "融券余额(亿)", "两融余额(亿)", "两融余额占A股流通市值比重",
    "融资买入额(亿)", "融券卖出额(亿)", "两融交易额(亿)", "两融交易额占A股交易额比重",
    "证券公司数量(家)", "营业部数量(家)", "个人投资者数量(万名)", "机构投资者数量(家)",
    "参与交易的投资者数量(名)", "有融资融券负债的投资者数量(名)",
    "可充抵保证金证券市值(亿元)", "担保资金(亿元)", "担保物总价值(亿元)", "平均维持担保比例",
]

METRICS = [
    dict(key="fin", no="①", name="融资余额", sub="全市场融资余额", unit="亿元", col=0, kind="money",
         rule="日变化 &gt; +30 亿 → 加杠杆；−30 ~ +30 亿 → 横盘止跌；&lt; −30 亿 → 仍在撤",
         thresholds=[]),
    dict(key="lev", no="②", name="杠杆水位", sub="两融余额 / A股流通市值",
         unit="%", col=3, kind="pct",
         rule="≥2.9% 过热；2.5%~2.9% 中性偏高；2.2%~2.5% 中性；&lt;2.2% 历史大底区",
         thresholds=[(2.2, "2.2%"), (2.5, "2.5%"), (2.9, "2.9%")]),
    dict(key="heat", no="③", name="交易热度", sub="两融交易额 / A股交易额",
         unit="%", col=7, kind="pct",
         rule="≥10% 亢奋；8%~10% 偏热；6%~8% 中性；&lt;6% 冰点",
         thresholds=[(6, "6%"), (8, "8%"), (10, "10%")]),
    dict(key="safe", no="④", name="安全垫", sub="平均维持担保比例",
         unit="%", col=17, kind="pct",
         rule="≥250% 安全；227%~250% 变薄；150%~227% 危险区；&lt;150% 逼近平仓",
         thresholds=[(150, "150%"), (227, "227%"), (250, "250%")]),
]


# ---------- 数据 ----------

def parse_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return from_excel(value).date()
        except Exception:
            return None
    if isinstance(value, str) and value.strip():
        s = value.strip()
        try:
            return datetime.strptime(s[:10], "%Y-%m-%d").date()
        except ValueError:
            try:
                return from_excel(float(s)).date()
            except Exception:
                return None
    return None


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def load_rows(path):
    wb = load_workbook(path, data_only=True)
    ws = wb[SHEET]
    rows = []
    for r in range(FIRST_ROW, LAST_ROW + 1):
        d = parse_date(ws.cell(row=r, column=1).value)
        if d is None:
            continue
        vals = [ws.cell(row=r, column=2 + i).value for i in range(N_FIELDS)]
        vals = [None if v == "" else v for v in vals]
        if any(v is not None and not is_number(v) for v in vals):
            continue
        if all(v is None for v in vals):
            continue
        rows.append((d, vals))
    wb.close()
    rows.sort(key=lambda x: x[0])
    return rows


def sanitize_rows(rows, verbose=False):
    """跳过周末记录与单日两融余额变动超过 100% 的明显脏数据。"""
    rows = sorted(rows, key=lambda x: x[0])
    out = []
    prev_total = None
    dropped = 0
    for d, vals in rows:
        total = vals[2] if len(vals) > 2 else None
        if d.weekday() >= 5:
            dropped += 1
            continue
        if prev_total not in (None, 0) and total is not None:
            if abs(total / prev_total - 1.0) > 1.0:
                dropped += 1
                continue
        out.append((d, vals))
        if total is not None:
            prev_total = total
    if dropped and verbose:
        print("看板已跳过 %d 条异常记录（周末或单日两融余额变动超过 100%%）。" % dropped)
    return out


def load_indices(path):
    """读取 沪深300 / 上证50 日线缓存，返回 {date: [hs300, sz50]}。"""
    out = {}
    if not os.path.exists(path):
        return out
    try:
        with open(path, encoding="utf-8-sig", newline="") as f:
            for row in csv.DictReader(f):
                d = parse_date((row.get("date") or "").strip())
                if d is None:
                    continue

                def num(key):
                    v = row.get(key)
                    if v in (None, ""):
                        return None
                    try:
                        return float(v)
                    except ValueError:
                        return None

                out[d] = [num("hs300"), num("sz50")]
    except Exception:
        return {}
    return out


# ---------- 动态阈值（滚动分位） ----------

def _pctile(sorted_vals, p):
    n = len(sorted_vals)
    if n == 1:
        return sorted_vals[0]
    k = (n - 1) * p / 100.0
    lo = int(math.floor(k))
    hi = min(lo + 1, n - 1)
    frac = k - lo
    return sorted_vals[lo] * (1 - frac) + sorted_vals[hi] * frac


def rolling_percentiles(values, window=DYN_WINDOW, min_periods=DYN_MIN):
    """对每个位置返回窗口内 p20/p50/p80 与当前值分位（0~100）。"""
    win = []
    q = deque()
    out = []
    for v in values:
        if v is not None:
            q.append(v)
            bisect.insort(win, v)
            while len(q) > window:
                old = q.popleft()
                win.pop(bisect.bisect_left(win, old))
        if v is None or len(win) < min_periods:
            out.append(None)
            continue
        out.append(dict(
            p20=_pctile(win, 20),
            p50=_pctile(win, 50),
            p80=_pctile(win, 80),
            pct=bisect.bisect_left(win, v) / float(len(win)) * 100.0,
        ))
    return out


def dyn_status(metric, pct):
    """把滚动分位映射成状态：语义与固定阈值保持一致。"""
    if pct is None:
        return "neutral", "待观察"
    key = metric["key"]
    if key == "fin":
        if pct >= 80:
            return "good", "加杠杆"
        if pct <= 20:
            return "critical", "仍在撤"
        return "warning", "横盘"
    if key == "lev":
        if pct >= 80:
            return "critical", "高位"
        if pct >= 50:
            return "warning", "中性偏高"
        if pct >= 20:
            return "good", "中性"
        return "good", "低位"
    if key == "heat":
        if pct >= 80:
            return "critical", "亢奋"
        if pct >= 50:
            return "warning", "偏热"
        if pct >= 20:
            return "good", "中性"
        return "info", "冰点"
    if key == "safe":
        if pct >= 80:
            return "good", "安全"
        if pct >= 50:
            return "good", "正常"
        if pct >= 20:
            return "warning", "变薄"
        return "serious", "危险"
    return "neutral", "—"


def build_dynamic(metric, disp):
    """构建某个指标的动态阈值序列。

    杠杆水位/交易热度/安全垫用数值本身；融资余额的固定规则看日变化，
    因此动态阈值也建在日变化上。
    """
    if metric["key"] == "fin":
        base = [None] + [None if (disp[i] is None or disp[i - 1] is None)
                         else disp[i] - disp[i - 1] for i in range(1, len(disp))]
        basis = "delta"
    else:
        base = disp
        basis = "level"
    stats = rolling_percentiles(base)
    statuses, tones = [], []
    for st in stats:
        tone, label = dyn_status(metric, st["pct"] if st else None)
        tones.append(tone)
        statuses.append(label)
    keys = ("p20", "p50", "p80", "pct")
    dyn = dict(basis=basis, statuses=statuses, tones=tones)
    for k in keys:
        dyn[k] = [None if st is None else round(st[k], 4) for st in stats]
    return dyn


def dyn_note(metric, dyn):
    """KPI 卡片下方的当前动态阈值摘要。"""
    # 取最后一个有分位的交易日
    last = None
    for i in range(len(dyn["pct"]) - 1, -1, -1):
        if dyn["pct"][i] is not None:
            last = i
            break
    if last is None:
        return "动态阈值：样本不足（需约 1 年数据）"
    p20, p50, p80 = dyn["p20"][last], dyn["p50"][last], dyn["p80"][last]
    pct = dyn["pct"][last]
    if metric["key"] == "fin":
        return ("近3年日变化分位 %.0f%% · 动态阈值 %+.1f / %+.1f 亿元"
                % (pct, p20, p80))
    return ("近3年分位 %.0f%% · 动态区间 %.2f%%–%.2f%%"
            % (pct, p20, p80))


def _corr(xs, ys):
    pairs = [(x, y) for x, y in zip(xs, ys)
             if x is not None and y is not None]
    n = len(pairs)
    if n < 30:
        return None
    mx = sum(p[0] for p in pairs) / n
    my = sum(p[1] for p in pairs) / n
    cov = sum((p[0] - mx) * (p[1] - my) for p in pairs)
    vx = sum((p[0] - mx) ** 2 for p in pairs)
    vy = sum((p[1] - my) ** 2 for p in pairs)
    if vx <= 0 or vy <= 0:
        return None
    return cov / math.sqrt(vx * vy)


def _lag_change(values, lag, mode):
    out = [None] * len(values)
    for i in range(lag, len(values)):
        a, b = values[i - lag], values[i]
        if a is None or b is None:
            continue
        if mode == "pct":
            if a == 0:
                continue
            out[i] = b / a - 1.0
        else:
            out[i] = b - a
    return out


def correlation_table(series, idx_rows, lag=5):
    """指标 5 日变化与沪深300/上证50 5 日涨跌的相关性。"""
    hs = [x[0] if x else None for x in idx_rows]
    sz = [x[1] if x else None for x in idx_rows]
    hs_ch = _lag_change(hs, lag, "pct")
    sz_ch = _lag_change(sz, lag, "pct")
    out = []
    for s in series:
        m = s["metric"]
        mode = "pct" if m["key"] == "fin" else "diff"
        ch = _lag_change(s["disp"], lag, mode)
        out.append(dict(key=m["key"], name=m["name"],
                        hs300=_corr(ch, hs_ch), sz50=_corr(ch, sz_ch)))
    return out


def display_value(metric, raw):
    if raw is None:
        return None
    return raw if metric["kind"] == "money" else raw * 100.0


def fmt_value(metric, v, with_unit=True):
    if v is None:
        return "—"
    if metric["kind"] == "money":
        return f"{v:,.2f}" + (" 亿元" if with_unit else "")
    return f"{v:,.2f}%"


def fmt_kpi(metric, v):
    if v is None:
        return "—"
    if metric["kind"] == "money":
        return f"{v:,.2f}"
    return f"{v:,.2f}%"


def status_of(metric, disp, i):
    """返回 (tone, label)。"""
    if i < 0 or i >= len(disp):
        return "neutral", "待观察"
    v = disp[i]
    if v is None:
        return "neutral", "—"
    if metric["key"] == "fin":
        if i == 0 or disp[i - 1] is None:
            return "neutral", "待观察"
        d = v - disp[i - 1]
        if d > 30:
            return "good", "加杠杆"
        if d > -30:
            return "warning", "横盘止跌"
        return "critical", "仍在撤"
    if metric["key"] == "lev":
        if v >= 2.9:
            return "critical", "过热"
        if v >= 2.5:
            return "warning", "中性偏高"
        if v >= 2.2:
            return "good", "中性/底部区"
        return "good", "历史大底区"
    if metric["key"] == "heat":
        if v >= 10:
            return "critical", "亢奋"
        if v >= 8:
            return "warning", "偏热"
        if v >= 6:
            return "good", "中性"
        return "info", "冰点"
    if metric["key"] == "safe":
        if v >= 250:
            return "good", "安全"
        if v >= 227:
            return "warning", "变薄"
        if v >= 150:
            return "serious", "危险区"
        return "critical", "逼近平仓"
    return "neutral", "—"


def conclusion_from_tones(tones):
    greens = tones.count("good")
    risks = sum(1 for t in tones if t in ("critical", "serious"))
    if greens >= 3:
        return dict(tone="good", title="杠杆端整体回暖",
                    text="余额止跌 + 水位合理 + 安全垫厚，可逐步乐观。")
    if risks >= 2:
        return dict(tone="critical", title="风险区",
                    text="热度过热或安全垫告急，注意回撤。")
    return dict(tone="warning", title="观察期",
                text="信号分化，等待杠杆、热度与安全垫形成共振后再动。")


def meter_html(metric, disp, i):
    """KPI 卡片下方的状态色条：色块表示区间，竖线表示当前值。"""
    cur = disp[i]
    if cur is None:
        return ""
    key = metric["key"]
    if key == "fin":
        prev = disp[i - 1] if i > 0 else None
        delta = (cur - prev) if prev is not None else 0.0
        span = max(60.0, abs(delta) * 1.15)
        lo, hi = -span, span
        zones = [(lo, -30, "critical"), (-30, 30, "warning"), (30, hi, "good")]
        ticks = [0]
        marker = delta
        caption = "固定阈值参考 −30 / 0 / +30 亿"
        cur_text = "日变化 %+.2f 亿元" % delta
    elif key == "lev":
        lo, hi = min(2.0, cur - 0.1), max(3.1, cur + 0.1)
        zones = [(lo, 2.5, "good"), (2.5, 2.9, "warning"), (2.9, hi, "critical")]
        ticks = [2.2]
        marker = cur
        caption = "固定阈值参考 2.2 / 2.5 / 2.9%"
        cur_text = "%.2f%%" % cur
    elif key == "heat":
        lo, hi = min(4.0, cur - 0.5), max(12.0, cur + 0.5)
        zones = [(lo, 6, "info"), (6, 8, "good"), (8, 10, "warning"), (10, hi, "critical")]
        ticks = []
        marker = cur
        caption = "固定阈值参考 6 / 8 / 10%"
        cur_text = "%.2f%%" % cur
    else:
        lo, hi = min(100.0, cur - 10), max(300.0, cur + 10)
        zones = [(lo, 150, "critical"), (150, 227, "serious"),
                 (227, 250, "warning"), (250, hi, "good")]
        ticks = []
        marker = cur
        caption = "固定阈值参考 150 / 227 / 250%"
        cur_text = "%.2f%%" % cur

    seg = "".join(
        f'<span class="zone tone-{tone}" style="flex-grow:{max(end - start, 0):.6f}"></span>'
        for start, end, tone in zones)
    divs = "".join(
        f'<span class="meter-div" style="left:{(end - lo) / (hi - lo) * 100:.3f}%"></span>'
        for _, end, _tone in zones[:-1])
    tick_html = "".join(
        f'<span class="meter-tick" style="left:{(t - lo) / (hi - lo) * 100:.3f}%"></span>'
        for t in ticks if lo < t < hi)
    pos = max(1.2, min(98.8, (marker - lo) / (hi - lo) * 100))
    aria = html.escape("色条，当前 %s；%s" % (cur_text, caption))
    return (f'<div class="meter-box">'
            f'<div class="meter" role="img" aria-label="{aria}">'
            f'<div class="meter-track">{seg}{divs}{tick_html}</div>'
            f'<span class="meter-pin" style="left:{pos:.2f}%"></span>'
            f'</div>'
            f'<p class="meter-cap">{caption}</p>'
            f'</div>')


# ---------- 图表 ----------

CW, CH = 600, 250
ML, MR, MT, MB = 64, 84, 20, 36
PL, PR, PT, PB = ML, CW - MR, MT, CH - MB
PW, PH = PR - PL, PB - PT


def nice_scale(lo, hi, target=4):
    if not hi > lo:
        pad = max(abs(lo) * 0.01, 1 if lo == 0 else 0.1)
        lo, hi = lo - pad, hi + pad
    span = hi - lo
    raw = span / max(target - 1, 1)
    mag = 10 ** math.floor(math.log10(raw)) if raw > 0 else 1
    step = 10 * mag
    for m in (1, 2, 2.5, 5, 10):
        s = m * mag
        if span / s <= target:
            step = s
            break
    lo2 = math.floor(lo / step) * step
    hi2 = math.ceil(hi / step) * step
    ticks, v, guard = [], lo2, 0
    while v <= hi2 + step * 1e-9 and guard < 60:
        ticks.append(round(v, 10))
        v += step
        guard += 1
    return lo2, hi2, ticks, step


def fmt_tick(metric, v, step):
    if metric["kind"] == "money":
        return f"{v:,.0f}"
    if step >= 1:
        return f"{v:.0f}%"
    if step >= 0.1:
        return f"{v:.1f}%"
    return f"{v:.2f}%"


def x_tick_indices(n, max_labels=6):
    if n <= max_labels:
        return list(range(n))
    return sorted(set(round(i * (n - 1) / (max_labels - 1)) for i in range(max_labels)))


def chart_svg(metric, points):
    disp = [p["disp"] for p in points]
    n = len(disp)
    bounds = disp + [t for t, _ in metric["thresholds"]]
    lo2, hi2, ticks, step = nice_scale(min(bounds), max(bounds))

    def y(v):
        return PT + (hi2 - v) / (hi2 - lo2) * PH

    def x(i):
        return PL + (PW / 2.0 if n == 1 else i * PW / float(n - 1))

    out = []
    out.append(f'<svg viewBox="0 0 {CW} {CH}" role="img" tabindex="0" '
               f'aria-label="{html.escape(metric["name"])}最近 {n} 个交易日走势">')

    for t in ticks:
        yy = y(t)
        out.append(f'<line class="grid" x1="{PL}" x2="{PR}" y1="{yy:.1f}" y2="{yy:.1f}"/>')
        out.append(f'<text class="tick" x="{PL - 9}" y="{yy + 3.5:.1f}" text-anchor="end">'
                   f'{fmt_tick(metric, t, step)}</text>')

    out.append(f'<line class="axis" x1="{PL}" x2="{PR}" y1="{PB}" y2="{PB}"/>')

    for tv, _label in metric["thresholds"]:
        if tv < lo2 - 1e-9 or tv > hi2 + 1e-9:
            continue
        yy = y(tv)
        out.append(f'<line class="thr" x1="{PL}" x2="{PR}" y1="{yy:.1f}" y2="{yy:.1f}"/>')

    if n > 1:
        line = " ".join(f'{"M" if i == 0 else "L"} {x(i):.1f},{y(disp[i]):.1f}'
                        for i in range(n))
        area = (f"M {x(0):.1f},{PB} " +
                " ".join(f"L {x(i):.1f},{y(disp[i]):.1f}" for i in range(n)) +
                f" L {x(n - 1):.1f},{PB} Z")
        out.append(f'<path class="series-area" d="{area}"/>')
        out.append(f'<path class="series-line" d="{line}"/>')

    if n <= 12:
        for i in range(n):
            out.append(f'<circle class="point" cx="{x(i):.1f}" cy="{y(disp[i]):.1f}" r="3.5"/>')
    elif n:
        out.append(f'<circle class="point" cx="{x(n - 1):.1f}" cy="{y(disp[-1]):.1f}" r="3.5"/>')

    if n:
        ey = min(max(y(disp[-1]) + 4, PT + 10), PB - 2)
        out.append(f'<text class="end-label" x="{PR + 10}" y="{ey:.1f}">'
                   f'{fmt_value(metric, disp[-1], with_unit=False)}</text>')

    for i in x_tick_indices(n):
        out.append(f'<text class="tick" x="{x(i):.1f}" y="{CH - 10}" text-anchor="middle">'
                   f'{points[i]["date"].strftime("%m-%d")}</text>')

    out.append(f'<line class="crosshair" x1="{PL}" x2="{PL}" y1="{PT}" y2="{PB}"/>')
    out.append(f'<circle class="hover-dot" cx="{PL}" cy="{PT}" r="5"/>')
    out.append("</svg>")

    meta = dict(
        name=metric["name"], unit=metric["unit"],
        dates=[p["date"].strftime("%Y-%m-%d") for p in points],
        display=[fmt_value(metric, p["disp"]) for p in points],
        status=[p["status"] or "" for p in points],
        px=[round(x(i), 1) for i in range(n)],
        py=[round(y(disp[i]), 1) for i in range(n)],
        w=CW, h=CH,
    )
    return "".join(out), meta


# ---------- HTML ----------

CSS = r"""
*,*::before,*::after{box-sizing:border-box}
:root{
  color-scheme:light;
  --page:#f9f9f9;--surface:#ffffff;--surface-2:#f3f4f6;
  --text:#191919;--text-2:#666666;--grid:#e7e7e7;--axis:#c2c2c2;
  --border:rgba(11,11,11,.10);
  --series:#257de0;
  --idx-hs300:#f47230;--idx-sz50:#00b894;
  --good:#0aac23;--warning:#fbb315;--serious:#f18a59;--critical:#dc3c3d;
  --info:#257de0;
  --success-text:#006c10;--danger-text:#dc3c3d;
  --shadow:0 1px 2px rgba(0,0,0,.05),0 10px 30px rgba(0,0,0,.06);
}
@media (prefers-color-scheme:dark){
  :root:where(:not([data-theme="light"])){
    color-scheme:dark;
    --page:#0b0b0b;--surface:#191919;--surface-2:#222222;
    --text:#efefef;--text-2:#9c9c9c;--grid:#303030;--axis:#474747;
    --border:rgba(255,255,255,.10);
    --series:#338ced;
    --idx-hs300:#e76624;--idx-sz50:#00a888;
    --info:#338ced;
    --success-text:#53c556;--danger-text:#eb6263;
    --shadow:0 1px 2px rgba(0,0,0,.4),0 12px 34px rgba(0,0,0,.45);
  }
}
:root[data-theme="dark"]{
  color-scheme:dark;
  --page:#0b0b0b;--surface:#191919;--surface-2:#222222;
  --text:#efefef;--text-2:#9c9c9c;--grid:#303030;--axis:#474747;
  --border:rgba(255,255,255,.10);
  --series:#338ced;--idx-hs300:#e76624;--idx-sz50:#00a888;--info:#338ced;
  --success-text:#53c556;--danger-text:#eb6263;
  --shadow:0 1px 2px rgba(0,0,0,.4),0 12px 34px rgba(0,0,0,.45);
}
html{-webkit-text-size-adjust:100%}
body{margin:0;background:var(--page);color:var(--text);line-height:1.55;
  font-family:system-ui,-apple-system,"Segoe UI","Microsoft YaHei","PingFang SC",sans-serif;
  -webkit-font-smoothing:antialiased}
.wrap{max-width:1180px;margin:0 auto;padding:32px 24px 56px}
.top{display:flex;justify-content:space-between;align-items:flex-start;gap:24px;margin-bottom:24px}
.eyebrow{margin:0 0 6px;font-size:12px;letter-spacing:.08em;text-transform:uppercase;color:var(--text-2)}
h1{margin:0;font-size:30px;line-height:1.2;letter-spacing:-.01em;font-weight:700}
.lede{margin:8px 0 0;font-size:13px;color:var(--text-2)}
.lede strong{color:var(--text);font-weight:600}
.sep{margin:0 8px;color:var(--axis)}
.theme-btn{flex:none;padding:7px 12px;border:1px solid var(--border);border-radius:9px;
  background:var(--surface);color:var(--text-2);font:inherit;font-size:12.5px;cursor:pointer}
.theme-btn:hover{background:var(--surface-2)}
.tone-good{--tone:var(--good)}
.tone-warning{--tone:var(--warning)}
.tone-serious{--tone:var(--serious)}
.tone-critical{--tone:var(--critical)}
.tone-info{--tone:var(--info)}
.tone-neutral{--tone:var(--axis)}
.conclusion{display:flex;gap:16px;align-items:flex-start;padding:20px 22px;margin-bottom:22px;
  background:var(--surface);background:color-mix(in srgb,var(--tone) 8%,var(--surface));
  border-left:4px solid var(--tone);border-radius:14px}
.concl-label{margin:0;font-size:11px;letter-spacing:.08em;color:var(--text-2);text-transform:uppercase}
.concl-title{margin:2px 0 3px;font-size:20px;font-weight:650;letter-spacing:-.01em}
.concl-text{margin:0;font-size:13px;color:var(--text-2)}
.dot{display:inline-block;flex:none;width:8px;height:8px;border-radius:50%;background:var(--tone)}
.dot.big{width:13px;height:13px;margin-top:5px}
.kpis{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px}
.kpi{padding:18px;border:1px solid var(--border);border-radius:16px;background:var(--surface);
  display:flex;flex-direction:column;gap:9px;min-width:0}
.kpi-head{display:flex;align-items:flex-start;justify-content:space-between;gap:8px}
.kpi-title{min-width:0}
.kpi-title h2{margin:0;font-size:14px;font-weight:650;display:inline}
.kpi-title .no{font-size:12px;color:var(--text-2);font-weight:600;margin-right:5px}
.kpi-sub{margin:2px 0 0;font-size:11.5px;color:var(--text-2);min-height:17px}
.kpi-value{margin:0;font-size:30px;font-weight:650;line-height:1.1;letter-spacing:-.02em}
.kpi-value .unit{font-size:13px;font-weight:500;color:var(--text-2);margin-left:5px;letter-spacing:0}
.kpi-delta{margin:0;font-size:12.5px;color:var(--text-2);font-variant-numeric:tabular-nums}
.kpi-delta.up{color:var(--success-text)}
.kpi-delta.down{color:var(--danger-text)}
.kpi-dyn{margin:2px 0 0;font-size:10.5px;line-height:1.45;color:var(--text-2);font-variant-numeric:tabular-nums}
.kpis.dyn-mode .meter-box{opacity:.55}
.mode-toggle{display:inline-flex;padding:2px;border:1px solid var(--border);border-radius:9px;background:var(--surface-2)}
.mode-btn{font:inherit;font-size:11.5px;padding:4px 9px;border:0;border-radius:7px;background:transparent;color:var(--text-2);cursor:pointer}
.mode-btn.active{background:var(--surface);color:var(--text);font-weight:600;box-shadow:0 1px 2px rgba(0,0,0,.08)}
.compare-card{margin-top:14px;padding:18px 18px 12px;border:1px solid var(--border);border-radius:16px;background:var(--surface)}
.compare-head{display:flex;justify-content:space-between;align-items:flex-start;gap:12px;flex-wrap:wrap}
.cmp-tabs{display:flex;flex-wrap:wrap;gap:6px}
.cmp-tab{font:inherit;font-size:12px;padding:5px 10px;border:1px solid var(--border);border-radius:8px;background:var(--surface);color:var(--text);cursor:pointer}
.cmp-tab:hover{background:var(--surface-2)}
.cmp-tab.active{border-color:var(--series);background:var(--surface-2);box-shadow:inset 0 0 0 1px var(--series)}
.legend{display:flex;flex-wrap:wrap;gap:12px;font-size:11.5px;color:var(--text-2);align-items:center}
.legend span{display:inline-flex;align-items:center;gap:5px;white-space:nowrap}
.lg{display:inline-block;width:14px;height:2px;border-radius:1px;background:var(--text-2)}
.lg-ind{background:var(--series)}
.lg-hs300{background:var(--idx-hs300)}
.lg-sz50{background:var(--idx-sz50)}
.compare-plot{position:relative;margin:12px 0 0}
.compare-plot svg{display:block;width:100%;height:auto;touch-action:pan-y;border-radius:8px}
.compare-plot svg:focus-visible{outline:2px solid var(--series);outline-offset:3px}
.idx-line{fill:none;stroke-width:1.6;stroke-linejoin:round;stroke-linecap:round}
.idx-hs300-line{stroke:var(--idx-hs300)}
.idx-sz50-line{stroke:var(--idx-sz50)}
.dyn-band{fill:var(--series);fill-opacity:.07}
.dyn-edge{fill:none;stroke:var(--series);stroke-width:1;stroke-dasharray:3 4;opacity:.45}
.dyn-mid{fill:none;stroke:var(--series);stroke-width:1;stroke-dasharray:1 5;opacity:.30}
.corr-card{margin-top:14px}
.corr-card .chip{font-size:11px;padding:2px 8px}
.meter-box{margin-top:2px}
.meter{position:relative;height:8px}
.meter-track{display:flex;height:8px;border-radius:4px;overflow:hidden;background:var(--surface-2)}
.zone{flex:1 1 0;height:100%;background:var(--tone)}
.meter-div{position:absolute;top:0;bottom:0;width:2px;background:var(--surface);transform:translateX(-50%)}
.meter-tick{position:absolute;top:0;bottom:0;width:1px;background:var(--surface);opacity:.85;transform:translateX(-50%)}
.meter-pin{position:absolute;top:-4px;height:16px;width:2px;background:var(--text);border-radius:1px;
  box-shadow:0 0 0 2px var(--surface);transform:translateX(-50%);z-index:2}
.meter-cap{margin:7px 0 0;font-size:10.5px;color:var(--text-2);font-variant-numeric:tabular-nums}
.chip{display:inline-flex;align-items:center;gap:6px;flex:none;padding:3px 9px;border-radius:999px;
  font-size:12px;font-weight:600;white-space:nowrap;
  background:var(--surface-2);background:color-mix(in srgb,var(--tone) 12%,var(--surface))}
.section-head{display:flex;justify-content:space-between;align-items:baseline;gap:16px;margin:34px 0 14px}
.section-head h2{margin:0;font-size:18px;font-weight:650;letter-spacing:-.01em}
.section-head p{margin:0;font-size:12.5px;color:var(--text-2);text-align:right}
.filters{display:flex;flex-wrap:wrap;align-items:center;gap:10px;margin:0 0 14px;padding:12px 14px;
  border:1px solid var(--border);border-radius:14px;background:var(--surface)}
.presets{display:flex;flex-wrap:wrap;gap:6px}
.preset,.ghost{font:inherit;font-size:12px;padding:5px 10px;border:1px solid var(--border);
  border-radius:8px;background:var(--surface);color:var(--text);cursor:pointer}
.preset:hover,.ghost:hover{background:var(--surface-2)}
.preset.active{border-color:var(--series);background:var(--surface-2);box-shadow:inset 0 0 0 1px var(--series)}
.date-field{display:inline-flex;align-items:center;gap:6px;font-size:12px;color:var(--text-2)}
.date-field input{font:inherit;font-size:12px;color:var(--text);background:var(--surface);
  border:1px solid var(--border);border-radius:8px;padding:4px 6px;color-scheme:inherit}
.filter-hint{font-size:11.5px;color:var(--text-2);margin-left:auto}
.table-note{padding:10px 0 0;font-size:12px;color:var(--text-2)}
.charts{display:grid;grid-template-columns:1fr;gap:14px}
.chart-card{padding:18px 18px 12px;border:1px solid var(--border);border-radius:16px;
  background:var(--surface);min-width:0}
.chart-head{display:flex;justify-content:space-between;align-items:flex-start;gap:12px}
.chart-head h3{margin:0;font-size:14px;font-weight:650}
.chart-head h3 .no{font-size:12px;color:var(--text-2);margin-right:5px}
.chart-sub{margin:2px 0 0;font-size:11.5px;color:var(--text-2)}
.chart-now{text-align:right;font-size:13px;font-weight:650;white-space:nowrap;font-variant-numeric:tabular-nums}
.chart-plot{position:relative;margin:12px 0 0}
.chart-plot svg{display:block;width:100%;height:auto;touch-action:pan-y;border-radius:8px}
.chart-plot svg:focus-visible{outline:2px solid var(--series);outline-offset:3px}
.chart-foot{margin:8px 0 0;padding-top:9px;border-top:1px solid var(--grid);
  font-size:11.5px;color:var(--text-2)}
.grid{stroke:var(--grid);stroke-width:1}
.axis{stroke:var(--axis);stroke-width:1}
.tick{fill:var(--text-2);font-size:10.5px;font-variant-numeric:tabular-nums}
.series-line{fill:none;stroke:var(--series);stroke-width:1.5;stroke-linejoin:round;stroke-linecap:round}
.series-area{fill:var(--series);fill-opacity:.10}
.point{fill:var(--series);stroke:var(--surface);stroke-width:2}
.end-label{fill:var(--text);font-size:10.5px;font-weight:650;font-variant-numeric:tabular-nums}
.thr{stroke:var(--axis);stroke-width:1;stroke-dasharray:4 4}
.thr-label{fill:var(--text-2);font-size:10px}
.crosshair{stroke:var(--axis);stroke-width:1;pointer-events:none;opacity:0;transition:opacity .1s}
.hover-dot{fill:var(--series);stroke:var(--surface);stroke-width:2;pointer-events:none;opacity:0;transition:opacity .1s}
.tooltip{position:absolute;left:0;top:0;z-index:5;min-width:96px;max-width:230px;padding:8px 10px;
  border:1px solid var(--border);border-radius:10px;background:var(--surface);box-shadow:var(--shadow);
  transform:translate(-50%,calc(-100% - 10px));opacity:0;visibility:hidden;
  transition:opacity .12s ease;pointer-events:none;font-variant-numeric:tabular-nums}
.tooltip.on{opacity:1;visibility:visible}
.tt-date{font-size:10.5px;color:var(--text-2)}
.tt-value{font-size:14px;font-weight:650;white-space:nowrap}
.tt-status{font-size:11px;color:var(--text-2);margin-top:2px}
.aux{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px;margin-top:22px}
.aux-item{padding:14px 16px;border:1px solid var(--border);border-radius:12px;background:var(--surface)}
.aux-label{margin:0;font-size:11.5px;color:var(--text-2)}
.aux-value{margin:4px 0 0;font-size:18px;font-weight:650}
.table-card{margin-top:26px;padding:4px 18px 14px;border:1px solid var(--border);border-radius:14px;
  background:var(--surface)}
.table-card summary{cursor:pointer;padding:14px 0;font-size:14px;font-weight:650;list-style:none}
.table-card summary::-webkit-details-marker{display:none}
.table-card summary::before{content:"▸ ";color:var(--text-2)}
.table-card[open] summary::before{content:"▾ "}
.table-scroll{overflow:auto;max-height:470px;border-top:1px solid var(--grid)}
table{border-collapse:collapse;width:100%;font-size:12.5px;font-variant-numeric:tabular-nums;white-space:nowrap}
th,td{padding:8px 10px;text-align:right;border-bottom:1px solid var(--grid)}
th{position:sticky;top:0;z-index:1;background:var(--surface);color:var(--text-2);font-weight:600}
td:first-child,th:first-child{text-align:left}
tbody tr:hover{background:var(--surface-2)}
.foot{margin-top:32px;padding-top:16px;border-top:1px solid var(--grid);display:flex;
  justify-content:space-between;gap:16px;flex-wrap:wrap;font-size:11.5px;color:var(--text-2)}
.empty{padding:64px 24px;text-align:center;color:var(--text-2);
  border:1px dashed var(--axis);border-radius:14px;background:var(--surface)}
@media (max-width:1000px){
  .kpis{grid-template-columns:repeat(2,minmax(0,1fr))}
  .aux{grid-template-columns:repeat(2,minmax(0,1fr))}
}
@media (max-width:860px){.charts{grid-template-columns:1fr}}
@media (max-width:640px){
  .end-label{display:none}
  .tick{font-size:17px}
  .thr{stroke-dasharray:3 5}
  .series-line{stroke-width:3.5}
  .point{r:8px}
  .hover-dot{r:8px}
}
@media (max-width:560px){
  .wrap{padding:22px 16px 40px}
  h1{font-size:24px}
  .top{flex-direction:column;gap:12px}
  .kpis,.aux{grid-template-columns:1fr}
  .kpi-value{font-size:27px}
  .section-head{flex-direction:column;align-items:flex-start;gap:4px}
  .section-head p{text-align:left}
  .filters{gap:8px}
  .filter-hint{margin-left:0;width:100%}
  .compare-head{flex-direction:column}
  .legend{font-size:11px}
  .cmp-tab{font-size:11.5px;padding:4px 8px}
}
@media (prefers-reduced-motion:reduce){*{transition:none!important}}
@media print{body{background:#fff}.theme-btn{display:none}.card,.kpi,.chart-card{break-inside:avoid}}
"""

HEAD = r"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__TITLE__</title>
<script>(function(){try{var t=localStorage.getItem('tworong-theme');if(t){document.documentElement.dataset.theme=t;}}catch(e){}})();</script>
<style>__CSS__</style>
</head>
<body>
<main class="wrap">
"""

# 仅 GitHub Pages 版本注入（本地双击的 HTML 不需要，避免 file:// 下 404）
PWA_HEAD = r"""<link rel="manifest" href="manifest.webmanifest">
<meta name="theme-color" content="#257de0">
<link rel="icon" type="image/png" sizes="256x256" href="rong.png">
<link rel="apple-touch-icon" href="apple-touch-icon.png">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="default">
<meta name="apple-mobile-web-app-title" content="两融看板">
<meta name="mobile-web-app-capable" content="yes">
"""

PWA_SCRIPT = r"""
<script>
if ('serviceWorker' in navigator && location.protocol.indexOf('http') === 0) {
  window.addEventListener('load', function () {
    navigator.serviceWorker.register('sw.js').catch(function () {});
  });
}
</script>
"""

SCRIPT = r"""
<script>
const DASH = __DATA__;
(function () {
  var root = document.documentElement;
  var btn = document.getElementById('themeBtn');
  function current() {
    if (root.dataset.theme) return root.dataset.theme;
    return window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
  }
  function setLabel() {
    if (!btn) return;
    var isDark = current() === 'dark';
    btn.textContent = isDark ? '浅色' : '深色';
    btn.setAttribute('aria-label', isDark ? '切换到浅色主题' : '切换到深色主题');
  }
  if (btn) {
    btn.addEventListener('click', function () {
      var next = current() === 'dark' ? 'light' : 'dark';
      root.dataset.theme = next;
      try { localStorage.setItem('tworong-theme', next); } catch (e) {}
      setLabel();
    });
    setLabel();
  }

  var dates = DASH.dates || [];
  var metrics = DASH.metrics || [];
  var tableData = DASH.table || {};
  var indices = DASH.indices || { hs300: [], sz50: [], names: ['沪深300', '上证50'] };
  var N = dates.length;
  if (!N) return;

  var W = 600, H = 250, ML = 64, MR = 84, MT = 20, MB = 36;
  var PL = ML, PR = W - MR, PT = MT, PB = H - MB, PW = PR - PL, PH = PB - PT;
  var CW2 = 720, CH2 = 430, ML2 = 58, MR2 = 68;
  var cards = Array.prototype.slice.call(document.querySelectorAll('.chart-card'));
  var fromEl = document.getElementById('fromDate');
  var toEl = document.getElementById('toDate');
  var infoEl = document.getElementById('rangeInfo');
  var summaryEl = document.getElementById('historySummary');
  var detailsEl = document.getElementById('historyDetails');
  var bodyEl = document.getElementById('historyBody');
  var presetBtns = Array.prototype.slice.call(document.querySelectorAll('.preset'));
  var modeBtns = Array.prototype.slice.call(document.querySelectorAll('.mode-btn'));
  var cmpTabs = Array.prototype.slice.call(document.querySelectorAll('.cmp-tab'));
  var compareSvg = document.querySelector('.compare-svg');
  var comparePlot = document.querySelector('.compare-plot');
  var cmpFoot = document.getElementById('cmpFoot');
  var cmpLegendName = document.getElementById('cmpLegendName');
  var conclusionBox = document.getElementById('conclusionBox');
  var conclTitle = document.getElementById('conclTitle');
  var conclText = document.getElementById('conclText');
  var state = { i0: 0, i1: N - 1 };
  var thresholdMode = DASH.defaultMode === 'fixed' ? 'fixed' : 'dynamic';
  var cmpMetric = 1;
  var wheelTimer = null;

  fromEl.min = dates[0]; fromEl.max = dates[N - 1];
  toEl.min = dates[0]; toEl.max = dates[N - 1];

  function fmtVal(m, v, withUnit) {
    if (v === null || v === undefined) return '—';
    if (m.kind === 'money') {
      var s = v.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      return withUnit === false ? s : s + ' 亿元';
    }
    return v.toFixed(2) + '%';
  }
  function fmtTick(m, v, step) {
    if (m.kind === 'money') return Math.round(v).toLocaleString('zh-CN');
    var dec = step >= 1 ? 0 : (step >= 0.1 ? 1 : 2);
    return v.toFixed(dec) + '%';
  }
  function niceScale(lo, hi, target) {
    target = target || 4;
    if (!(hi > lo)) {
      var pad = Math.max(Math.abs(lo) * 0.01, lo === 0 ? 1 : 0.1);
      lo -= pad; hi += pad;
    }
    var span = hi - lo, raw = span / Math.max(target - 1, 1);
    var mag = Math.pow(10, Math.floor(Math.log10(raw || 1)));
    var step = 10 * mag;
    var cands = [1, 2, 2.5, 5, 10];
    for (var i = 0; i < cands.length; i++) {
      var s = cands[i] * mag;
      if (span / s <= target) { step = s; break; }
    }
    var lo2 = Math.floor(lo / step) * step;
    var hi2 = Math.ceil(hi / step) * step;
    var ticks = [], v = lo2, g = 0;
    while (v <= hi2 + step * 1e-9 && g < 80) {
      ticks.push(+v.toFixed(10)); v += step; g++;
    }
    return { lo: lo2, hi: hi2, ticks: ticks, step: step };
  }
  function dateLabel(iso, span) {
    if (span > 1095) return iso.slice(0, 4);
    if (span > 365) return iso.slice(0, 7);
    return iso.slice(5);
  }
  function lowerBound(iso) {
    var lo = 0, hi = N;
    while (lo < hi) { var mid = (lo + hi) >> 1; if (dates[mid] < iso) lo = mid + 1; else hi = mid; }
    return lo;
  }
  function upperBound(iso) {
    var lo = 0, hi = N;
    while (lo < hi) { var mid = (lo + hi) >> 1; if (dates[mid] <= iso) lo = mid + 1; else hi = mid; }
    return lo - 1;
  }
  function spanDays(i0, i1) {
    if (i1 < i0) return 0;
    var a = new Date(dates[i0] + 'T00:00:00');
    var b = new Date(dates[i1] + 'T00:00:00');
    return Math.round((b - a) / 86400000);
  }
  function setActive(target) {
    presetBtns.forEach(function (b) { b.classList.toggle('active', b === target); });
  }
  function clearActive() { presetBtns.forEach(function (b) { b.classList.remove('active'); }); }
  function nearestIndex(px, xx) {
    var best = 0, bd = Infinity;
    for (var i = 0; i < px.length; i++) {
      var dd = Math.abs(px[i] - xx);
      if (dd < bd) { bd = dd; best = i; }
    }
    return best;
  }
  function fmtCell(v, kind) {
    if (v === null || v === undefined) return '—';
    if (kind === 'money') return v.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    if (kind === 'idx') return v.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    if (kind === 'pct') return v.toFixed(2) + '%';
    if (kind === 'delta') return (v > 0 ? '+' : '') + v.toFixed(2);
    return String(v);
  }

  function activeStats(m) {
    return (thresholdMode === 'dynamic' && m.dyn) ? (m.dyn.statuses || []) : (m.statuses || []);
  }
  function activeTones(m) {
    return (thresholdMode === 'dynamic' && m.dyn) ? (m.dyn.tones || []) : (m.tones || []);
  }
  function segmentsOf(a, b) {
    var segs = [], cur = [];
    for (var i = 0; i < a.length; i++) {
      if (a[i] === null || a[i] === undefined || b[i] === null || b[i] === undefined) {
        if (cur.length) { segs.push(cur); cur = []; }
      } else {
        cur.push(i);
      }
    }
    if (cur.length) segs.push(cur);
    return segs;
  }
  function bandPath(seg, lo, hi, xpos, ypos) {
    var d = 'M ' + xpos(seg[0]).toFixed(1) + ',' + ypos(hi[seg[0]]).toFixed(1);
    for (var k = 1; k < seg.length; k++) d += ' L ' + xpos(seg[k]).toFixed(1) + ',' + ypos(hi[seg[k]]).toFixed(1);
    for (var k2 = seg.length - 1; k2 >= 0; k2--) d += ' L ' + xpos(seg[k2]).toFixed(1) + ',' + ypos(lo[seg[k2]]).toFixed(1);
    return d + ' Z';
  }
  function polyPath(seg, arr, xpos, ypos) {
    var d = 'M ' + xpos(seg[0]).toFixed(1) + ',' + ypos(arr[seg[0]]).toFixed(1);
    for (var k = 1; k < seg.length; k++) d += ' L ' + xpos(seg[k]).toFixed(1) + ',' + ypos(arr[seg[k]]).toFixed(1);
    return d;
  }

  function hideHover(plot) {
    var st = plot._state;
    if (!st) return;
    if (st.tip) {
      st.tip.classList.remove('on');
      st.tip.style.left = '0px';
      st.tip.style.top = '0px';
    }
    if (st.cross) st.cross.style.opacity = '0';
    if (st.dot) st.dot.style.opacity = '0';
    st.active = -1;
  }

  function showHover(plot, j) {
    var st = plot._state;
    if (!st || j < 0 || j >= st.vals.length) return;
    st.active = j;
    var v = st.vals[j], x = st.px[j], yy = st.py[j];
    st.cross.setAttribute('x1', x); st.cross.setAttribute('x2', x);
    st.cross.style.opacity = '1';
    if (yy === null) {
      st.dot.style.opacity = '0';
    } else {
      st.dot.setAttribute('cx', x); st.dot.setAttribute('cy', yy);
      st.dot.style.opacity = '1';
    }
    var tip = st.tip;
    while (tip.firstChild) tip.removeChild(tip.firstChild);
    var d = document.createElement('div'); d.className = 'tt-date'; d.textContent = st.ds[j]; tip.appendChild(d);
    var vv = document.createElement('div'); vv.className = 'tt-value'; vv.textContent = fmtVal(st.m, v, true); tip.appendChild(vv);
    if (st.stats[j] && st.stats[j] !== '—') {
      var ss = document.createElement('div'); ss.className = 'tt-status'; ss.textContent = st.stats[j]; tip.appendChild(ss);
    }
    var srect = st.svg.getBoundingClientRect();
    var prect = plot.getBoundingClientRect();
    var left = (srect.left - prect.left) + (x / W) * srect.width;
    var top = (srect.top - prect.top) + ((yy === null ? PT + PH / 2 : yy) / H) * srect.height;
    tip.style.left = left + 'px';
    tip.style.top = top + 'px';
    tip.classList.add('on');
    var half = tip.offsetWidth / 2 + 4;
    tip.style.left = Math.max(half, Math.min(prect.width - half, left)) + 'px';
  }

  function renderChart(card, idx) {
    var m = metrics[idx];
    if (!m) return;
    var svg = card.querySelector('.chart-svg');
    var plot = card.querySelector('.chart-plot');
    var tip = card.querySelector('.tooltip');
    hideHover(plot);
    var i0 = state.i0, i1 = state.i1;
    if (i1 < i0) {
      svg.innerHTML = '<text class="tick" x="' + (W / 2) + '" y="' + (H / 2) + '" text-anchor="middle">当前区间无交易日</text>';
      svg.setAttribute('aria-label', m.name + ' 当前区间无数据');
      plot._state = null;
      return;
    }
    var vals = m.values.slice(i0, i1 + 1);
    var ds = dates.slice(i0, i1 + 1);
    var stats = activeStats(m).slice(i0, i1 + 1);
    var dynOn = thresholdMode === 'dynamic' && !!m.dyn;
    var dynLevel = dynOn && m.dyn.basis !== 'delta';
    var d20 = dynLevel ? (m.dyn.p20 || []).slice(i0, i1 + 1) : null;
    var d50 = dynLevel ? (m.dyn.p50 || []).slice(i0, i1 + 1) : null;
    var d80 = dynLevel ? (m.dyn.p80 || []).slice(i0, i1 + 1) : null;
    var nonNull = [];
    for (var q = 0; q < vals.length; q++) if (vals[q] !== null && vals[q] !== undefined) nonNull.push(vals[q]);
    if (!nonNull.length) {
      svg.innerHTML = '<text class="tick" x="' + (W / 2) + '" y="' + (H / 2) + '" text-anchor="middle">当前区间无数据</text>';
      svg.setAttribute('aria-label', m.name + ' 当前区间无数据');
      plot._state = null;
      return;
    }
    var bounds = nonNull.slice();
    if (dynLevel) {
      for (var q2 = 0; q2 < d20.length; q2++) {
        if (d20[q2] !== null) bounds.push(d20[q2]);
        if (d80[q2] !== null) bounds.push(d80[q2]);
      }
    } else if (!dynOn) {
      (m.thresholds || []).forEach(function (t) { bounds.push(t[0]); });
    }
    var sc = niceScale(Math.min.apply(null, bounds), Math.max.apply(null, bounds));
    var len = vals.length;
    function xpos(j) { return PL + (len === 1 ? PW / 2 : j * PW / (len - 1)); }
    function ypos(v) { return PT + (sc.hi - v) / (sc.hi - sc.lo) * PH; }
    var out = [];
    sc.ticks.forEach(function (t) {
      var yy = ypos(t);
      out.push('<line class="grid" x1="' + PL + '" x2="' + PR + '" y1="' + yy.toFixed(1) + '" y2="' + yy.toFixed(1) + '"/>');
      out.push('<text class="tick" x="' + (PL - 9) + '" y="' + (yy + 3.5).toFixed(1) + '" text-anchor="end">' + fmtTick(m, t, sc.step) + '</text>');
    });
    out.push('<line class="axis" x1="' + PL + '" x2="' + PR + '" y1="' + PB + '" y2="' + PB + '"/>');
    if (dynLevel) {
      segmentsOf(d20, d80).forEach(function (seg) {
        out.push('<path class="dyn-band" d="' + bandPath(seg, d20, d80, xpos, ypos) + '"/>');
        out.push('<path class="dyn-edge" d="' + polyPath(seg, d20, xpos, ypos) + '"/>');
        out.push('<path class="dyn-edge" d="' + polyPath(seg, d80, xpos, ypos) + '"/>');
        if (d50) out.push('<path class="dyn-mid" d="' + polyPath(seg, d50, xpos, ypos) + '"/>');
      });
    } else if (!dynOn) {
      (m.thresholds || []).forEach(function (t) {
        if (t[0] >= sc.lo && t[0] <= sc.hi) {
          var yy = ypos(t[0]);
          out.push('<line class="thr" x1="' + PL + '" x2="' + PR + '" y1="' + yy.toFixed(1) + '" y2="' + yy.toFixed(1) + '"/>');
        }
      });
    }
    var runs = [], cur = [];
    for (var j = 0; j < len; j++) {
      if (vals[j] === null || vals[j] === undefined) {
        if (cur.length) { runs.push(cur); cur = []; }
      } else {
        cur.push(j);
      }
    }
    if (cur.length) runs.push(cur);
    runs.forEach(function (run) {
      if (run.length < 2) return;
      var line = 'M ' + xpos(run[0]).toFixed(1) + ',' + ypos(vals[run[0]]).toFixed(1);
      var area = 'M ' + xpos(run[0]).toFixed(1) + ',' + PB + ' L ' + xpos(run[0]).toFixed(1) + ',' + ypos(vals[run[0]]).toFixed(1);
      for (var k = 1; k < run.length; k++) {
        var pt = ' L ' + xpos(run[k]).toFixed(1) + ',' + ypos(vals[run[k]]).toFixed(1);
        line += pt; area += pt;
      }
      area += ' L ' + xpos(run[run.length - 1]).toFixed(1) + ',' + PB + ' Z';
      out.push('<path class="series-area" d="' + area + '"/>');
      out.push('<path class="series-line" d="' + line + '"/>');
    });
    var lastJ = -1;
    for (var j2 = len - 1; j2 >= 0; j2--) if (vals[j2] !== null && vals[j2] !== undefined) { lastJ = j2; break; }
    if (nonNull.length <= 30) {
      runs.forEach(function (run) {
        run.forEach(function (jj) {
          out.push('<circle class="point" cx="' + xpos(jj).toFixed(1) + '" cy="' + ypos(vals[jj]).toFixed(1) + '" r="3.5"/>');
        });
      });
    } else if (lastJ >= 0) {
      out.push('<circle class="point" cx="' + xpos(lastJ).toFixed(1) + '" cy="' + ypos(vals[lastJ]).toFixed(1) + '" r="3.5"/>');
    }
    if (lastJ >= 0) {
      var ey = Math.min(Math.max(ypos(vals[lastJ]) + 4, PT + 10), PB - 2);
      out.push('<text class="end-label" x="' + (PR + 10) + '" y="' + ey.toFixed(1) + '">' + fmtVal(m, vals[lastJ], false) + '</text>');
    }
    var span = spanDays(i0, i1);
    var idxs = [];
    if (len <= 6) { for (var z = 0; z < len; z++) idxs.push(z); }
    else { for (var z2 = 0; z2 < 6; z2++) idxs.push(Math.round(z2 * (len - 1) / 5)); }
    idxs = idxs.filter(function (v, ix, a) { return a.indexOf(v) === ix; });
    idxs.forEach(function (j3) {
      out.push('<text class="tick" x="' + xpos(j3).toFixed(1) + '" y="' + (H - 10) + '" text-anchor="middle">' + dateLabel(ds[j3], span) + '</text>');
    });
    out.push('<line class="crosshair" x1="' + PL + '" x2="' + PL + '" y1="' + PT + '" y2="' + PB + '"/>');
    out.push('<circle class="hover-dot" cx="' + PL + '" cy="' + PT + '" r="5"/>');
    svg.innerHTML = out.join('');
    svg.setAttribute('aria-label', m.name + '，' + ds[0] + ' 至 ' + ds[ds.length - 1] + ' 走势');
    var px = [], py = [];
    for (var jj2 = 0; jj2 < len; jj2++) {
      px.push(xpos(jj2));
      py.push((vals[jj2] === null || vals[jj2] === undefined) ? null : ypos(vals[jj2]));
    }
    plot._state = {
      m: m, vals: vals, ds: ds, stats: stats, px: px, py: py,
      svg: svg, tip: tip, i0: i0, i1: i1, active: -1,
      cross: svg.querySelector('.crosshair'), dot: svg.querySelector('.hover-dot')
    };
  }

  function renderTable() {
    if (!detailsEl || !detailsEl.open) return;
    var i0 = state.i0, i1 = state.i1;
    if (i1 < i0) { bodyEl.innerHTML = ''; return; }
    var fin = tableData.fin || [], two = tableData.two || [], lev = tableData.lev || [];
    var trade = tableData.trade || [], heat = tableData.heat || [], safe = tableData.safe || [];
    var hs300 = tableData.hs300 || [], sz50 = tableData.sz50 || [];
    var rows = [];
    for (var k = i1; k >= i0; k--) {
      var d = fin[k], prev = k > 0 ? fin[k - 1] : null;
      var delta = (d !== null && d !== undefined && prev !== null && prev !== undefined) ? d - prev : null;
      rows.push('<tr><td>' + dates[k] + '</td>' +
        '<td>' + fmtCell(d, 'money') + '</td>' +
        '<td>' + fmtCell(delta, 'delta') + '</td>' +
        '<td>' + fmtCell(two[k], 'money') + '</td>' +
        '<td>' + fmtCell(lev[k], 'pct') + '</td>' +
        '<td>' + fmtCell(trade[k], 'money') + '</td>' +
        '<td>' + fmtCell(heat[k], 'pct') + '</td>' +
        '<td>' + fmtCell(safe[k], 'pct') + '</td>' +
        '<td>' + fmtCell(hs300[k], 'idx') + '</td>' +
        '<td>' + fmtCell(sz50[k], 'idx') + '</td></tr>');
    }
    bodyEl.innerHTML = rows.join('');
  }

  function fmtIdx(v) {
    if (v === null || v === undefined) return '—';
    return v.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function renderCompare() {
    if (!compareSvg || !comparePlot) return;
    var m = metrics[cmpMetric];
    if (!m) return;
    var i0 = state.i0, i1 = state.i1;
    var tip = comparePlot.querySelector('.tooltip');
    if (i1 < i0) {
      compareSvg.innerHTML = '<text class="tick" x="' + (CW2 / 2) + '" y="' + (CH2 / 2) + '" text-anchor="middle">当前区间无交易日</text>';
      comparePlot._state = null;
      return;
    }
    var vals = m.values.slice(i0, i1 + 1);
    var ds = dates.slice(i0, i1 + 1);
    var stats = activeStats(m).slice(i0, i1 + 1);
    var hs = (indices.hs300 || []).slice(i0, i1 + 1);
    var sz = (indices.sz50 || []).slice(i0, i1 + 1);
    var len = vals.length;
    if (!len) return;

    var vv = [], iv = [];
    for (var q = 0; q < len; q++) {
      if (vals[q] !== null && vals[q] !== undefined) vv.push(vals[q]);
      if (hs[q] !== null && hs[q] !== undefined) iv.push(hs[q]);
      if (sz[q] !== null && sz[q] !== undefined) iv.push(sz[q]);
    }
    if (!vv.length && !iv.length) {
      compareSvg.innerHTML = '<text class="tick" x="' + (CW2 / 2) + '" y="' + (CH2 / 2) + '" text-anchor="middle">当前区间无对比数据</text>';
      comparePlot._state = null;
      return;
    }

    var T0 = 28, TPH = 180, TB = T0 + TPH;
    var B0 = 246, BPH = 128, BB = B0 + BPH;
    var PL2 = ML2, PR2 = CW2 - MR2, PW2 = PR2 - PL2;
    var sc1 = niceScale(vv.length ? Math.min.apply(null, vv) : 0,
                        vv.length ? Math.max.apply(null, vv) : 1, 4);
    var sc2 = niceScale(iv.length ? Math.min.apply(null, iv) : 0,
                        iv.length ? Math.max.apply(null, iv) : 1, 6);
    function xp(j) { return PL2 + (len === 1 ? PW2 / 2 : j * PW2 / (len - 1)); }
    function y1(v) { return T0 + (sc1.hi - v) / (sc1.hi - sc1.lo) * TPH; }
    function y2(v) { return B0 + (sc2.hi - v) / (sc2.hi - sc2.lo) * BPH; }
    function cmpTick(v, step) {
      if (m.kind === 'money') return Math.round(v).toLocaleString('zh-CN');
      var dec = step >= 1 ? 0 : (step >= 0.1 ? 1 : 2);
      return v.toFixed(dec) + '%';
    }
    function idxTick(v, step) {
      return Math.round(v).toLocaleString('zh-CN');
    }
    function areaPath(run) {
      var d = 'M ' + xp(run[0]).toFixed(1) + ',' + TB + ' L ' + xp(run[0]).toFixed(1) + ',' + y1(vals[run[0]]).toFixed(1);
      for (var k = 1; k < run.length; k++) d += ' L ' + xp(run[k]).toFixed(1) + ',' + y1(vals[run[k]]).toFixed(1);
      return d + ' L ' + xp(run[run.length - 1]).toFixed(1) + ',' + TB + ' Z';
    }

    var out = [];
    // 上面板：指标
    sc1.ticks.forEach(function (t) {
      var yy = y1(t);
      out.push('<line class="grid" x1="' + PL2 + '" x2="' + PR2 + '" y1="' + yy.toFixed(1) + '" y2="' + yy.toFixed(1) + '"/>');
      out.push('<text class="tick" x="' + (PL2 - 8) + '" y="' + (yy + 3.5).toFixed(1) + '" text-anchor="end">' + cmpTick(t, sc1.step) + '</text>');
    });
    out.push('<text class="tick" x="' + PL2 + '" y="' + (T0 - 4) + '">' + m.name +
             (m.kind === 'money' ? '（亿元）' : (m.kind === 'pct' ? '（%）' : '')) + '</text>');
    out.push('<line class="axis" x1="' + PL2 + '" x2="' + PR2 + '" y1="' + TB + '" y2="' + TB + '"/>');

    // 下面板：指数
    sc2.ticks.forEach(function (t) {
      var yy = y2(t);
      out.push('<line class="grid" x1="' + PL2 + '" x2="' + PR2 + '" y1="' + yy.toFixed(1) + '" y2="' + yy.toFixed(1) + '"/>');
      out.push('<text class="tick" x="' + (PL2 - 8) + '" y="' + (yy + 3.5).toFixed(1) + '" text-anchor="end">' + idxTick(t, sc2.step) + '</text>');
    });
    out.push('<text class="tick" x="' + PL2 + '" y="' + (B0 - 6) + '">指数点位</text>');
    out.push('<line class="axis" x1="' + PL2 + '" x2="' + PR2 + '" y1="' + BB + '" y2="' + BB + '"/>');

    // 指标面积 + 线
    segmentsOf(vals, vals).forEach(function (run) {
      if (run.length < 2) return;
      out.push('<path class="series-area" d="' + areaPath(run) + '"/>');
      out.push('<path class="series-line" d="' + polyPath(run, vals, xp, y1) + '"/>');
    });
    // 指数线
    segmentsOf(hs, hs).forEach(function (run) {
      if (run.length >= 2) out.push('<path class="idx-line idx-hs300-line" d="' + polyPath(run, hs, xp, y2) + '"/>');
    });
    segmentsOf(sz, sz).forEach(function (run) {
      if (run.length >= 2) out.push('<path class="idx-line idx-sz50-line" d="' + polyPath(run, sz, xp, y2) + '"/>');
    });

    // 端点直接标注
    var lastV = -1, lastH = -1, lastS = -1;
    for (var j = len - 1; j >= 0; j--) {
      if (lastV < 0 && vals[j] !== null && vals[j] !== undefined) lastV = j;
      if (lastH < 0 && hs[j] !== null && hs[j] !== undefined) lastH = j;
      if (lastS < 0 && sz[j] !== null && sz[j] !== undefined) lastS = j;
    }
    if (lastV >= 0) {
      out.push('<text class="end-label" x="' + (PR2 + 6) + '" y="' + (y1(vals[lastV]) + 4).toFixed(1) + '">' + fmtVal(m, vals[lastV], false) + '</text>');
    }
    if (lastH >= 0) {
      out.push('<text class="end-label" x="' + (PR2 + 6) + '" y="' + (y2(hs[lastH]) + 4).toFixed(1) + '">沪深300</text>');
    }
    if (lastS >= 0) {
      out.push('<text class="end-label" x="' + (PR2 + 6) + '" y="' + (y2(sz[lastS]) + 14).toFixed(1) + '">上证50</text>');
    }

    // x 轴标签
    var span = spanDays(i0, i1);
    var idxs = [];
    if (len <= 6) { for (var z = 0; z < len; z++) idxs.push(z); }
    else { for (var z2 = 0; z2 < 6; z2++) idxs.push(Math.round(z2 * (len - 1) / 5)); }
    idxs = idxs.filter(function (v, ix, a) { return a.indexOf(v) === ix; });
    idxs.forEach(function (j3) {
      out.push('<text class="tick" x="' + xp(j3).toFixed(1) + '" y="' + (CH2 - 10) + '" text-anchor="middle">' + dateLabel(ds[j3], span) + '</text>');
    });

    out.push('<line class="crosshair" x1="' + PL2 + '" x2="' + PL2 + '" y1="' + T0 + '" y2="' + BB + '"/>');
    out.push('<circle class="hover-dot" cx="' + PL2 + '" cy="' + T0 + '" r="5"/>');
    out.push('<circle class="hover-dot" cx="' + PL2 + '" cy="' + T0 + '" r="5"/>');
    out.push('<circle class="hover-dot" cx="' + PL2 + '" cy="' + T0 + '" r="5"/>');
    compareSvg.innerHTML = out.join('');
    compareSvg.setAttribute('aria-label', m.name + '与沪深300、上证50，' + ds[0] + ' 至 ' + ds[ds.length - 1] + ' 对比');

    var px = [], py1 = [], py2 = [], py3 = [];
    for (var jj = 0; jj < len; jj++) {
      px.push(xp(jj));
      py1.push(vals[jj] === null || vals[jj] === undefined ? null : y1(vals[jj]));
      py2.push(hs[jj] === null || hs[jj] === undefined ? null : y2(hs[jj]));
      py3.push(sz[jj] === null || sz[jj] === undefined ? null : y2(sz[jj]));
    }
    var dots = compareSvg.querySelectorAll('.hover-dot');
    comparePlot._state = {
      m: m, vals: vals, stats: stats, hs: hs, sz: sz, ds: ds, px: px,
      py1: py1, py2: py2, py3: py3, svg: compareSvg, tip: tip,
      midY: T0 + TPH / 2,
      cross: compareSvg.querySelector('.crosshair'),
      dots: dots, active: -1
    };
    if (cmpFoot) {
      cmpFoot.textContent = '上：' + m.name + '；下：沪深300 / 上证50 收盘点位。两段各自使用左轴，区间与上方筛选同步。';
    }
  }

  function hideCompare(plot) {
    var st = plot._state;
    if (!st) return;
    if (st.tip) { st.tip.classList.remove('on'); st.tip.style.left = '0px'; st.tip.style.top = '0px'; }
    if (st.cross) st.cross.style.opacity = '0';
    for (var i = 0; i < st.dots.length; i++) st.dots[i].style.opacity = '0';
    st.active = -1;
  }

  function showCompare(plot, j) {
    var st = plot._state;
    if (!st || j < 0 || j >= st.vals.length) return;
    st.active = j;
    var x = st.px[j];
    st.cross.setAttribute('x1', x); st.cross.setAttribute('x2', x);
    st.cross.style.opacity = '1';
    var ys = [st.py1[j], st.py2[j], st.py3[j]];
    for (var i = 0; i < st.dots.length; i++) {
      var d = st.dots[i];
      if (ys[i] === null) { d.style.opacity = '0'; }
      else { d.setAttribute('cx', x); d.setAttribute('cy', ys[i]); d.style.opacity = '1'; }
    }
    var tip = st.tip;
    while (tip.firstChild) tip.removeChild(tip.firstChild);
    function add(cls, text) {
      var el = document.createElement('div');
      el.className = cls; el.textContent = text; tip.appendChild(el);
    }
    add('tt-date', st.ds[j]);
    add('tt-value', st.m.name + ' ' + fmtVal(st.m, st.vals[j], true));
    if (st.stats[j] && st.stats[j] !== '—') add('tt-status', st.stats[j]);
    add('tt-status', '沪深300 ' + fmtIdx(st.hs[j]) + ' · 上证50 ' + fmtIdx(st.sz[j]));
    var srect = st.svg.getBoundingClientRect();
    var prect = plot.getBoundingClientRect();
    var left = (srect.left - prect.left) + (x / CW2) * srect.width;
    var top = (srect.top - prect.top) + ((ys[0] === null ? st.midY : ys[0]) / CH2) * srect.height;
    tip.style.left = left + 'px';
    tip.style.top = top + 'px';
    tip.classList.add('on');
    var half = tip.offsetWidth / 2 + 4;
    tip.style.left = Math.max(half, Math.min(prect.width - half, left)) + 'px';
  }

  function updateKPIs() {
    var kpis = document.querySelector('.kpis');
    if (kpis) kpis.classList.toggle('dyn-mode', thresholdMode === 'dynamic');
    metrics.forEach(function (m, i) {
      var chip = document.getElementById('kpiChip-' + i);
      if (!chip) return;
      var tone, label;
      if (thresholdMode === 'dynamic' && m.dyn) {
        tone = m.dyn.tones[N - 1];
        label = m.dyn.statuses[N - 1];
      } else {
        tone = m.tones[N - 1];
        label = m.statuses[N - 1];
      }
      chip.className = 'chip tone-' + (tone || 'neutral');
      chip.innerHTML = '<i class="dot"></i>' + (label || '—');
    });
  }

  function updateConclusion() {
    if (!conclusionBox || !conclTitle || !conclText) return;
    var tones = metrics.map(function (m) {
      if (thresholdMode === 'dynamic' && m.dyn) return m.dyn.tones[N - 1];
      return m.tones[N - 1];
    });
    var greens = 0, risks = 0;
    tones.forEach(function (t) {
      if (t === 'good') greens++;
      if (t === 'critical' || t === 'serious') risks++;
    });
    var tone, title, text;
    if (greens >= 3) {
      tone = 'good'; title = '杠杆端整体回暖';
      text = '余额止跌 + 水位合理 + 安全垫厚，可逐步乐观。';
    } else if (risks >= 2) {
      tone = 'critical'; title = '风险区';
      text = '热度过热或安全垫告急，注意回撤。';
    } else {
      tone = 'warning'; title = '观察期';
      text = '信号分化，等待杠杆、热度与安全垫形成共振后再动。';
    }
    conclusionBox.className = 'conclusion tone-' + tone;
    conclTitle.textContent = title;
    conclText.textContent = text;
  }

  function updateChartFoots() {
    metrics.forEach(function (m, i) {
      var el = document.getElementById('chartFoot-' + i);
      if (!el) return;
      if (thresholdMode === 'dynamic' && m.dyn) {
        if (m.dyn.basis === 'delta') {
          el.textContent = '动态阈值作用于日变化：' + m.dynNote + '（近3年滚动 20/80 分位）。';
        } else {
          el.textContent = '动态阈值：近3年滚动 20/80 分位带（虚线），中线为中位数 · ' + m.dynNote;
        }
      } else {
        el.innerHTML = '<span class="thr-note">虚线为阈值 · </span>' + m.rule;
      }
    });
  }

  function setThresholdMode(mode) {
    thresholdMode = mode === 'fixed' ? 'fixed' : 'dynamic';
    modeBtns.forEach(function (b) {
      b.classList.toggle('active', b.getAttribute('data-thr') === thresholdMode);
    });
    updateKPIs();
    updateConclusion();
    updateChartFoots();
    renderAll();
  }

  function renderAll() {
    var i0 = state.i0, i1 = state.i1;
    var count = i1 >= i0 ? i1 - i0 + 1 : 0;
    infoEl.textContent = count ? ('显示 ' + count + ' / ' + N + ' 个交易日') : '当前区间无交易日';
    summaryEl.textContent = '历史数据（当前区间，最新在前，共 ' + count + ' 行）';
    cards.forEach(function (card, ix) { renderChart(card, ix); });
    renderCompare();
    updateKPIs();
    updateConclusion();
    updateChartFoots();
    if (detailsEl && detailsEl.open) renderTable();
  }

  function applyRange() {
    var f = fromEl.value || dates[0], t = toEl.value || dates[N - 1];
    if (f < dates[0]) f = dates[0];
    if (f > dates[N - 1]) f = dates[N - 1];
    if (t < dates[0]) t = dates[0];
    if (t > dates[N - 1]) t = dates[N - 1];
    if (f > t) { var tmp = f; f = t; t = tmp; }
    fromEl.value = f; toEl.value = t;
    var i0 = lowerBound(f), i1 = upperBound(t);
    if (i0 > i1) { state.i0 = 0; state.i1 = -1; } else { state.i0 = i0; state.i1 = i1; }
    renderAll();
  }

  cards.forEach(function (card) {
    var plot = card.querySelector('.chart-plot');
    plot.addEventListener('pointermove', function (e) {
      var st = plot._state;
      if (!st) return;
      var r = st.svg.getBoundingClientRect();
      var xx = (e.clientX - r.left) / r.width * W;
      showHover(plot, nearestIndex(st.px, xx));
    });
    plot.addEventListener('pointerleave', function () { hideHover(plot); });
    plot.addEventListener('keydown', function (e) {
      var st = plot._state;
      if (!st) return;
      if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
        e.preventDefault();
        var j = st.active < 0 ? st.vals.length - 1 : st.active + (e.key === 'ArrowRight' ? 1 : -1);
        j = Math.max(0, Math.min(st.vals.length - 1, j));
        showHover(plot, j);
      }
    });
    plot.addEventListener('wheel', function (e) {
      var st = plot._state;
      if (!st || state.i1 < state.i0) return;
      e.preventDefault();
      var r = st.svg.getBoundingClientRect();
      var xx = (e.clientX - r.left) / r.width * W;
      var j = nearestIndex(st.px, xx);
      var gi = st.i0 + j;
      var len = st.i1 - st.i0 + 1;
      var factor = e.deltaY > 0 ? 1.25 : 0.8;
      var newLen = Math.max(5, Math.min(N, Math.round(len * factor)));
      if (newLen === len) return;
      var ratio = len > 1 ? (gi - st.i0) / (len - 1) : 0.5;
      var n0 = Math.max(0, Math.min(N - newLen, gi - Math.round(ratio * (newLen - 1))));
      fromEl.value = dates[n0];
      toEl.value = dates[n0 + newLen - 1];
      clearActive();
      hideHover(plot);
      if (wheelTimer) clearTimeout(wheelTimer);
      wheelTimer = setTimeout(applyRange, 70);
    }, { passive: false });
  });

  modeBtns.forEach(function (b) {
    b.addEventListener('click', function () {
      setThresholdMode(b.getAttribute('data-thr'));
    });
  });

  cmpTabs.forEach(function (b) {
    b.addEventListener('click', function () {
      cmpMetric = parseInt(b.getAttribute('data-cmp'), 10) || 0;
      cmpTabs.forEach(function (x) { x.classList.toggle('active', x === b); });
      if (cmpLegendName && metrics[cmpMetric]) cmpLegendName.textContent = metrics[cmpMetric].name;
      renderCompare();
    });
  });

  if (comparePlot) {
    comparePlot.addEventListener('pointermove', function (e) {
      var st = comparePlot._state;
      if (!st) return;
      var r = st.svg.getBoundingClientRect();
      var xx = (e.clientX - r.left) / r.width * CW2;
      showCompare(comparePlot, nearestIndex(st.px, xx));
    });
    comparePlot.addEventListener('pointerleave', function () { hideCompare(comparePlot); });
    comparePlot.addEventListener('keydown', function (e) {
      var st = comparePlot._state;
      if (!st) return;
      if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
        e.preventDefault();
        var j = st.active < 0 ? st.vals.length - 1 : st.active + (e.key === 'ArrowRight' ? 1 : -1);
        j = Math.max(0, Math.min(st.vals.length - 1, j));
        showCompare(comparePlot, j);
      }
    });
  }

  presetBtns.forEach(function (b) {
    b.addEventListener('click', function () {
      var days = parseInt(b.getAttribute('data-days'), 10) || 0;
      if (!days) {
        fromEl.value = dates[0]; toEl.value = dates[N - 1];
      } else {
        var end = new Date(dates[N - 1] + 'T00:00:00');
        end.setDate(end.getDate() - days);
        var iso = end.getFullYear() + '-' + ('0' + (end.getMonth() + 1)).slice(-2) + '-' + ('0' + end.getDate()).slice(-2);
        fromEl.value = iso < dates[0] ? dates[0] : iso;
        toEl.value = dates[N - 1];
      }
      setActive(b);
      applyRange();
    });
  });
  fromEl.addEventListener('change', function () { clearActive(); applyRange(); });
  toEl.addEventListener('change', function () { clearActive(); applyRange(); });
  var reset = document.getElementById('resetRange');
  if (reset) reset.addEventListener('click', function () {
    fromEl.value = dates[0]; toEl.value = dates[N - 1];
    setActive(presetBtns[0]); applyRange();
  });
  if (detailsEl) detailsEl.addEventListener('toggle', function () { if (detailsEl.open) renderTable(); });

  window.addEventListener('resize', function () {
    document.querySelectorAll('.tooltip').forEach(function (t) {
      t.classList.remove('on'); t.style.left = '0px'; t.style.top = '0px';
    });
    document.querySelectorAll('.crosshair,.hover-dot').forEach(function (e) { e.style.opacity = '0'; });
  });
  window.addEventListener('beforeprint', function () {
    if (detailsEl) { detailsEl.open = true; renderTable(); }
  });

  fromEl.value = dates[0];
  toEl.value = dates[N - 1];
  setActive(presetBtns[0]);
  renderAll();
})();
</script>

"""


def render_dashboard(rows, pwa=False, verbose=False):
    rows = sanitize_rows(rows, verbose=verbose)
    n = len(rows)
    generated = datetime.now().strftime("%Y-%m-%d %H:%M")
    latest = rows[-1][0] if rows else None
    title_date = latest.strftime("%Y-%m-%d") if latest else "暂无数据"

    head = HEAD.replace("__TITLE__", "两融每日体检看板 · " + title_date).replace("__CSS__", CSS)
    if pwa:
        head = head.replace("</head>", PWA_HEAD + "</head>")
    parts = [head]

    # header
    if latest:
        lede = (f'数据日期 <strong>{latest.strftime("%Y-%m-%d")}'
                f'（周{WEEKDAY[latest.weekday()]}）</strong>'
                f'<span class="sep">·</span>共 {n} 个交易日'
                f'<span class="sep">·</span>更新于 {generated}')
    else:
        lede = "还没有数据，请先运行导入。"
    parts.append(f"""
<header class="top">
  <div>
    <p class="eyebrow">中证数据 · 融资融券 T+1</p>
    <h1>两融每日体检看板</h1>
    <p class="lede">{lede}</p>
  </div>
  <button class="theme-btn" id="themeBtn" type="button" aria-label="切换主题">深色</button>
</header>
""")

    if not rows:
        parts.append('<div class="empty">暂无数据。把中证下载的 xlsx 放进下载文件夹，运行 <strong>导入数据.bat</strong> 后刷新本页。</div>')
        parts.append("""
<footer class="foot">
  <span>数据来源：中证数据 csdata.cn（T+1 披露）· 指数：东方财富公开行情。</span>
  <span>本页仅作数据整理与规则化观察，不构成投资建议。</span>
</footer>
</main>
""")
        empty_data = dict(generated=generated, metrics=[])
        parts.append(SCRIPT.replace("__DATA__", json.dumps(empty_data, ensure_ascii=False)))
        if pwa:
            parts.append(PWA_SCRIPT)
        parts.append("\n</body>\n</html>\n")
        return "".join(parts)

    # derived series
    base_dir = os.path.dirname(os.path.abspath(__file__))
    idx_map = load_indices(os.path.join(base_dir, INDEX_FILE))
    idx_rows = [idx_map.get(r[0], [None, None]) for r in rows]
    series = []
    for m in METRICS:
        disp = [display_value(m, r[1][m["col"]]) for r in rows]
        stats = [status_of(m, disp, i)[1] for i in range(n)]
        tones = [status_of(m, disp, i)[0] for i in range(n)]
        dyn = build_dynamic(m, disp)
        series.append(dict(metric=m, disp=disp, stats=stats, tones=tones,
                           dyn=dyn, dyn_note=dyn_note(m, dyn)))

    def latest_status(s):
        if DEFAULT_THRESHOLD_MODE == "dynamic":
            return s["dyn"]["tones"][-1], s["dyn"]["statuses"][-1]
        return s["tones"][-1], s["stats"][-1]

    if n < 2:
        concl = dict(tone="neutral", title="数据不足",
                     text="至少需要 2 个交易日才能判断方向，请继续导入。")
    else:
        concl = conclusion_from_tones([latest_status(s)[0] for s in series])
    corr = correlation_table(series, idx_rows)

    # conclusion
    parts.append(f"""
<section class="conclusion tone-{concl["tone"]}" id="conclusionBox">
  <span class="dot big" aria-hidden="true"></span>
  <div>
    <p class="concl-label">综合结论</p>
    <p class="concl-title" id="conclTitle">{concl["title"]}</p>
    <p class="concl-text" id="conclText">{concl["text"]}</p>
  </div>
</section>
""")

    # KPI cards
    cards = ['<section class="kpis" aria-label="四项核心指标">']
    for i, s in enumerate(series):
        m = s["metric"]
        cur = s["disp"][-1]
        prev = s["disp"][-2] if n >= 2 else None
        tone, label = latest_status(s)
        if prev is None or cur is None:
            delta = "较前日 —"
            delta_cls = ""
        else:
            d = cur - prev
            if abs(d) < 0.005:
                delta = "较前日 持平"
            elif m["kind"] == "money":
                delta = f"较前日 {d:+,.2f} 亿元"
            else:
                delta = f"较前日 {d:+.2f} 个百分点"
            delta_cls = ""
            if m["key"] == "fin" and abs(d) >= 0.005:
                delta_cls = "up" if d > 0 else "down"
        unit = f'<span class="unit">{m["unit"]}</span>' if m["kind"] == "money" else ""
        sub = f'<p class="kpi-sub">{m["sub"]}</p>' if m.get("sub") else '<p class="kpi-sub"></p>'
        meter = meter_html(m, s["disp"], n - 1)
        cards.append(f"""
<article class="kpi" data-i="{i}">
  <div class="kpi-head">
    <div class="kpi-title">
      <span class="no">{m["no"]}</span><h2>{m["name"]}</h2>
      {sub}
    </div>
    <span class="chip tone-{tone}" id="kpiChip-{i}"><i class="dot"></i>{label}</span>
  </div>
  <p class="kpi-value">{fmt_kpi(m, cur)}{unit}</p>
  <p class="kpi-delta {delta_cls}">{delta}</p>
  {meter}
  <p class="kpi-dyn">{s["dyn_note"]}</p>
</article>""")
    cards.append("</section>")
    parts.append("".join(cards))

    # charts + date range filter
    dyn_active = " active" if DEFAULT_THRESHOLD_MODE == "dynamic" else ""
    fixed_active = "" if DEFAULT_THRESHOLD_MODE == "dynamic" else " active"
    parts.append(f"""
<div class="section-head">
  <h2>四指标趋势 · 动态阈值</h2>
  <p id="rangeInfo">全部 {n} 个交易日</p>
</div>
<div class="filters" aria-label="日期区间与阈值模式">
  <div class="presets">
    <button type="button" class="preset active" data-days="0">全部</button>
    <button type="button" class="preset" data-days="365">近1年</button>
    <button type="button" class="preset" data-days="183">近6月</button>
    <button type="button" class="preset" data-days="92">近3月</button>
    <button type="button" class="preset" data-days="31">近1月</button>
  </div>
  <div class="mode-toggle" role="group" aria-label="阈值模式">
    <button type="button" class="mode-btn{dyn_active}" data-thr="dynamic" title="近 3 年滚动 20/80 分位">动态阈值</button>
    <button type="button" class="mode-btn{fixed_active}" data-thr="fixed" title="2.2/2.5/2.9 等固定阈值">固定阈值</button>
  </div>
  <label class="date-field">从 <input type="date" id="fromDate"></label>
  <label class="date-field">到 <input type="date" id="toDate"></label>
  <button type="button" class="ghost" id="resetRange">重置</button>
  <span class="filter-hint">滚轮缩放 · 区间同时作用于四张图、指数对比和下方表格</span>
</div>
<section class="charts" aria-label="四指标趋势图">""")

    for idx, s in enumerate(series):
        m = s["metric"]
        thr = '<span class="thr-note">虚线为阈值 · </span>' if m["thresholds"] else ""
        parts.append(f"""
<article class="chart-card" data-metric="{idx}">
  <div class="chart-head">
    <div>
      <h3><span class="no">{m["no"]}</span>{m["name"]}</h3>
      <p class="chart-sub">{m.get("sub") or m["unit"]}</p>
    </div>
    <div class="chart-now">{fmt_value(m, s["disp"][-1])}</div>
  </div>
  <div class="chart-plot">
    <svg class="chart-svg" viewBox="0 0 600 250" role="img" tabindex="0"></svg>
    <div class="tooltip" role="tooltip"></div>
  </div>
  <p class="chart-foot" id="chartFoot-{idx}">{thr}{m["rule"]}</p>
</article>""")
    parts.append("</section>")

    # 指数对比 + 动态阈值相关性
    cmp_tabs = "".join(
        f'<button type="button" class="cmp-tab{" active" if i == 1 else ""}" '
        f'data-cmp="{i}">{m["name"]}</button>'
        for i, m in enumerate(METRICS))
    corr_rows = []
    for c, s in zip(corr, series):
        pct = None
        for v in reversed(s["dyn"]["pct"]):
            if v is not None:
                pct = v
                break
        tone, label = dyn_status(s["metric"], pct)
        hs = "—" if c["hs300"] is None else f'{c["hs300"]:+.2f}'
        sz = "—" if c["sz50"] is None else f'{c["sz50"]:+.2f}'
        pct_txt = "—" if pct is None else f"{pct:.0f}%"
        corr_rows.append(
            f'<tr><td>{c["name"]}</td><td>{hs}</td><td>{sz}</td>'
            f'<td>{pct_txt}</td><td><span class="chip tone-{tone}">'
            f'<i class="dot"></i>{label}</span></td></tr>')
    parts.append(f"""
<div class="section-head">
  <h2>指数对比 · 沪深300 / 上证50</h2>
  <p>上下分屏、同一时间轴，避免双轴误读</p>
</div>
<section class="compare-card" aria-label="指标与指数对比">
  <div class="compare-head">
    <div class="cmp-tabs" role="group" aria-label="选择对比指标">{cmp_tabs}</div>
    <div class="legend" aria-label="图例">
      <span><i class="lg lg-ind"></i><span id="cmpLegendName">杠杆水位</span></span>
      <span><i class="lg lg-hs300"></i>沪深300</span>
      <span><i class="lg lg-sz50"></i>上证50</span>
    </div>
  </div>
  <div class="compare-plot">
    <svg class="compare-svg" viewBox="0 0 720 430" role="img" tabindex="0" aria-label="所选指标与沪深300、上证50走势对比"></svg>
    <div class="tooltip" role="tooltip"></div>
  </div>
  <p class="chart-foot" id="cmpFoot">上：所选指标；下：指数收盘点位。两段各自使用左轴，区间与上方筛选同步。</p>
</section>
<div class="table-card corr-card">
  <div class="table-scroll">
    <table>
      <thead><tr>
        <th>指标</th><th>与沪深300（5日变化）</th><th>与上证50（5日变化）</th>
        <th>近3年分位</th><th>动态状态</th>
      </tr></thead>
      <tbody>{''.join(corr_rows)}</tbody>
    </table>
  </div>
  <p class="table-note">相关性基于 5 个交易日变化：融资余额用涨跌幅，杠杆水位/交易热度/安全垫用百分点变化，指数用涨跌幅；全样本计算。融资余额的分位/动态状态基于日变化，其余基于指标值。正相关＝同向，负相关＝反向。</p>
</div>
""")

    # aux
    last_vals = rows[-1][1]
    def _fmt(v, spec):
        return "—" if v is None else format(v, spec)
    aux_items = [
        ("有融资融券负债的投资者数量（名）", _fmt(last_vals[13], ",.0f")),
        ("参与交易的投资者数量（名）", _fmt(last_vals[12], ",.0f")),
        ("担保物总价值（亿元）", _fmt(last_vals[16], ",.2f")),
        ("可充抵保证金证券市值（亿元）", _fmt(last_vals[14], ",.2f")),
    ]
    aux = ['<section class="aux" aria-label="辅助观察">']
    for label, value in aux_items:
        aux.append(f'<div class="aux-item"><p class="aux-label">{label}</p>'
                   f'<p class="aux-value">{value}</p></div>')
    aux.append("</section>")
    parts.append("".join(aux))

    # table view (filled by JS for the selected range)
    parts.append(f"""
<details class="table-card" id="historyDetails">
  <summary id="historySummary">历史数据（最新在前，共 {n} 个交易日）</summary>
  <div class="table-scroll">
    <table>
      <thead><tr>
        <th>日期</th><th>融资余额(亿)</th><th>日变化(亿)</th><th>两融余额(亿)</th>
        <th>两融余额/流通市值</th><th>两融交易额(亿)</th><th>两融交易额占比</th>
        <th>平均维保比例</th><th>沪深300</th><th>上证50</th>
      </tr></thead>
      <tbody id="historyBody"></tbody>
    </table>
  </div>
  <noscript><p class="table-note">启用 JavaScript 后可查看图表和按日期筛选的历史数据。</p></noscript>
</details>
""")

    parts.append(f"""
<footer class="foot">
  <span>数据来源：中证数据 csdata.cn（T+1 披露）· 指数：东方财富公开行情 · 生成于 {generated}</span>
  <span>本页仅作数据整理与规则化观察，不构成投资建议。</span>
</footer>
</main>
""")

    data = dict(
        generated=generated,
        defaultMode=DEFAULT_THRESHOLD_MODE,
        dates=[r[0].isoformat() for r in rows],
        metrics=[dict(
            name=s["metric"]["name"], sub=s["metric"].get("sub", ""),
            unit=s["metric"]["unit"], kind=s["metric"]["kind"],
            rule=s["metric"]["rule"],
            thresholds=[[t, lab] for t, lab in s["metric"]["thresholds"]],
            values=s["disp"], statuses=s["stats"], tones=s["tones"],
            dyn=s["dyn"], dynNote=s["dyn_note"],
        ) for s in series],
        indices=dict(
            hs300=[x[0] for x in idx_rows],
            sz50=[x[1] for x in idx_rows],
            names=["沪深300", "上证50"],
        ),
        table=dict(
            fin=[r[1][0] for r in rows],
            two=[r[1][2] for r in rows],
            lev=[None if r[1][3] is None else r[1][3] * 100 for r in rows],
            trade=[r[1][6] for r in rows],
            heat=[None if r[1][7] is None else r[1][7] * 100 for r in rows],
            safe=[None if r[1][17] is None else r[1][17] * 100 for r in rows],
            hs300=[x[0] for x in idx_rows],
            sz50=[x[1] for x in idx_rows],
        ),
    )
    script = SCRIPT.replace("__DATA__", json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/"))
    parts.append(script)
    if pwa:
        parts.append(PWA_SCRIPT)
    parts.append("\n</body>\n</html>\n")
    return "".join(parts)


def write_dashboard(rows, out_path, pwa=False, verbose=False):
    text = render_dashboard(rows, pwa=pwa, verbose=verbose)
    folder = os.path.dirname(os.path.abspath(out_path))
    if folder:
        os.makedirs(folder, exist_ok=True)
    tmp = out_path + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)
    os.replace(tmp, out_path)
    return out_path


def main():
    base = os.path.dirname(os.path.abspath(__file__))
    tpl = sys.argv[1] if len(sys.argv) > 1 else os.path.join(base, "template.xlsx")
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(base, DASHBOARD_NAME)
    rows = load_rows(tpl)
    write_dashboard(rows, out, verbose=True)
    print("看板已生成：%s（%d 个交易日）" % (out, len(sanitize_rows(rows))))
    # 同时更新 GitHub Pages 站点（docs/index.html 带 PWA 头，可直接安装到手机桌面）
    docs_dir = os.path.join(base, "docs")
    if len(sys.argv) <= 2 and os.path.isdir(docs_dir):
        docs_out = os.path.join(docs_dir, "index.html")
        write_dashboard(rows, docs_out, pwa=True)
        print("手机版页面已更新：%s" % docs_out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
