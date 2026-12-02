# -*- coding: utf-8 -*-
"""
中证数据两融日报 -> 两融每日体检模板 自动导入
读取下载文件夹内所有 xlsx 的 C3:C20，数据日期以文件内 C2 单元格为准，
按日期顺序写入模板「原始数据」sheet 第 3~4000 行的数据区（A=日期，B~S=18 个字段），
并合并同目录的 历史数据.json（由 fetch_history.py 生成，允许历史字段为空），
最后同步生成 HTML 看板（默认放在模板同目录：两融每日体检看板.html）。
用法: python import_data.py [模板路径] [下载文件夹] [看板输出路径]
不带参数时使用下方 DEFAULT_TEMPLATE / DEFAULT_DIR。
"""
import json
import os
import re
import sys
import shutil
import warnings
from datetime import datetime, date

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

warnings.filterwarnings("ignore", message="Workbook contains no default style.*")

DEFAULT_TEMPLATE = r"D:\Claudeee\twoRong\template.xlsx"
DEFAULT_DIR = r"D:\Claudeee\twoRong\download"
SHEET = "原始数据"
DATA_FIRST_ROW, DATA_LAST_ROW = 3, 4000  # 「每日体检」公式取数区 A3:A4000
VALUE_COL = 3                            # 下载文件里数值所在列：C 列
DATE_CELL = "C2"                         # 下载文件里的数据日期
N_FIELDS = 18
DASHBOARD_NAME = "两融每日体检看板.html"
HISTORY_JSON = os.path.join(os.path.dirname(os.path.abspath(__file__)), "历史数据.json")


def log(msg):
    print(msg, flush=True)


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


def read_report(path):
    """返回 (C2 日期, [C3:C20 共 18 个值])"""
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    inner = ws[DATE_CELL].value
    vals = [ws.cell(row=r, column=VALUE_COL).value for r in range(3, 21)]
    wb.close()
    return inner, vals


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def check_vals(vals):
    """18 个字段：允许空值，但至少要有一个数值，非空值必须是数字。"""
    if len(vals) != N_FIELDS:
        return False
    has = False
    for v in vals:
        if v is None or v == "":
            continue
        if not is_number(v):
            return False
        has = True
    return has


def load_history(path):
    """读取 fetch_history.py 生成的 历史数据.json。"""
    if not os.path.exists(path):
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
    except Exception as e:
        log("历史数据.json 读取失败：%s" % e)
        return {}
    out = {}
    for row in data.get("rows", []):
        try:
            d = date.fromisoformat(row["date"])
            vals = row.get("fields") or []
            if check_vals(vals):
                out[d] = [float(v) if is_number(v) else None for v in vals]
        except Exception:
            continue
    if out:
        ds = sorted(out)
        log("历史数据.json：%d 个交易日（%s ~ %s）" % (len(out), ds[0], ds[-1]))
    return out


def backup(path):
    try:
        shutil.copy2(path, path + ".bak")
    except Exception as e:
        log("  备份失败（继续执行）：%s" % e)


def update_dashboard(rows, path):
    try:
        base = os.path.dirname(os.path.abspath(__file__))
        if base not in sys.path:
            sys.path.insert(0, base)
        from dashboard import write_dashboard
        write_dashboard(rows, path)
        log("看板已更新：" + path)
        # GitHub Pages 实际发布的是 docs/index.html（带 PWA 头），必须同步生成
        docs_out = os.path.join(base, "docs", "index.html")
        write_dashboard(rows, docs_out, pwa=True)
        log("手机版已更新：" + docs_out)
    except Exception as e:
        log("看板生成失败：%s" % e)


def main():
    tpl = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_TEMPLATE
    folder = sys.argv[2] if len(sys.argv) > 2 else DEFAULT_DIR
    dash = sys.argv[3] if len(sys.argv) > 3 else os.path.join(
        os.path.dirname(os.path.abspath(tpl)), DASHBOARD_NAME)

    if not os.path.exists(tpl):
        log("模板不存在: " + tpl)
        return 1
    if not os.path.isdir(folder):
        log("下载文件夹不存在: " + folder)
        return 1

    files = [f for f in sorted(os.listdir(folder))
             if f.lower().endswith((".xlsx", ".xls"))
             and not f.startswith("~$")]

    incoming, skipped = {}, []
    for f in files:
        try:
            inner, vals = read_report(os.path.join(folder, f))
        except Exception as e:
            skipped.append((f, "读取失败: %s" % e))
            continue
        d = parse_date(inner)
        if d is None:
            skipped.append((f, "文件内 %s 没有有效日期" % DATE_CELL))
            continue
        vals = [None if v == "" else v for v in vals]
        if not check_vals(vals):
            skipped.append((f, "C3:C20 没有有效数值"))
            continue
        if d in incoming:
            log("  提示：%s 与 %s 的日期同为 %s，保留前者"
                % (f, incoming[d][0], d))
            continue
        incoming[d] = (f, vals)

    wb = load_workbook(tpl)
    if SHEET not in wb.sheetnames:
        log("模板中找不到工作表: " + SHEET)
        return 1
    ws = wb[SHEET]

    existing, dirty_rows = {}, []
    for r in range(DATA_FIRST_ROW, ws.max_row + 1):
        d = parse_date(ws.cell(row=r, column=1).value)
        if d is None:
            continue
        vals = [ws.cell(row=r, column=2 + i).value for i in range(N_FIELDS)]
        vals = [None if v == "" else v for v in vals]
        if not check_vals(vals):
            dirty_rows.append(r)          # 有日期但整行没有有效数值
            continue
        if d in existing:
            dirty_rows.append(r)          # 重复日期
            continue
        existing[d] = vals
        if r > DATA_LAST_ROW:
            dirty_rows.append(r)          # 跑到公式区外，搬运后清除

    history = load_history(HISTORY_JSON)
    added = {d: v for d, v in incoming.items() if d not in existing}
    new_hist = {d: v for d, v in history.items()
                if d not in existing and d not in incoming}
    changed_hist = any(d in existing and history[d] != existing[d] for d in history)

    merged = dict(existing)
    merged.update(history)                  # 历史数据优先于模板里的旧值
    merged.update({d: vals for d, (f, vals) in incoming.items()})
    merged = sorted(merged.items())

    if len(merged) > DATA_LAST_ROW - DATA_FIRST_ROW + 1:
        log("数据行超过 %d，已停止写入，请先清理模板。" % (DATA_LAST_ROW - DATA_FIRST_ROW + 1))
        return 1

    if not added and not new_hist and not changed_hist and not dirty_rows:
        log("没有需要导入的新数据。")
        for f, r in skipped:
            log("  跳过 %s：%s" % (f, r))
        update_dashboard(merged, dash)
        return 0

    backup(tpl)

    for i, (d, vals) in enumerate(merged):
        r = DATA_FIRST_ROW + i
        cell = ws.cell(row=r, column=1, value=datetime(d.year, d.month, d.day))
        if not cell.number_format or cell.number_format == "General":
            cell.number_format = "yyyy-mm-dd"
        for j, v in enumerate(vals):
            # 注意：openpyxl 的 value=None 不会清空单元格，必须显式赋值
            ws.cell(row=r, column=2 + j).value = v
    # 清空数据区尾部及功能区外的脏行（保留行格式）
    for r in range(DATA_FIRST_ROW + len(merged), DATA_LAST_ROW + 1):
        for c in range(1, N_FIELDS + 2):
            ws.cell(row=r, column=c).value = None
    for r in dirty_rows:
        if r > DATA_LAST_ROW:
            for c in range(1, N_FIELDS + 2):
                ws.cell(row=r, column=c).value = None

    try:
        wb.calculation.fullCalcOnLoad = True   # 让 Excel 打开时重算公式
    except Exception:
        pass
    wb.save(tpl)
    log("-" * 46)
    for d in sorted(added):
        log("  已导入 %s  ← %s" % (d, added[d][0]))
    log("-" * 46)
    if new_hist:
        hs = sorted(new_hist)
        log("历史数据新增 %d 条（%s ~ %s）" % (len(new_hist), hs[0], hs[-1]))
    log("本次新增 %d 条（文件 %d + 历史 %d），已存在跳过 %d 条，异常跳过 %d 条"
        % (len(added) + len(new_hist), len(added), len(new_hist),
           len(incoming) - len(added), len(skipped)))
    log("模板当前共 %d 个交易日" % len(merged))
    for f, r in skipped:
        log("  跳过 %s：%s" % (f, r))
    if dirty_rows:
        log("已清理脏行：%s" % ", ".join(str(r) for r in dirty_rows))
    log("模板已保存：" + tpl)
    update_dashboard(merged, dash)
    return 0


if __name__ == "__main__":
    sys.exit(main())
