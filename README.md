# 两融每日体检工具

从 **中证数据（csdata.cn）** 抓取融资融券每日数据，导入 Excel 存档，并生成一份**可缩放、可深色模式**的 HTML 看板。

> 数据来源：中证数据 csdata.cn 公开数据。本项目仅做数据整理与规则化观察，**不构成投资建议**。

## 数据来源

- 近期栏目：[融资融券市场每日数据统计](https://www.csdata.cn/cmsmc/cgfb/rzrqsj/rzrqscmrsjtj/index.html)
  - 43 页 / 428 条记录
  - 对应 `download/*.xlsx` 和 `fetch_csdata.py`
- 深度历史：[融资融券市场日度历史数据统计](https://www.csdata.cn/cmsmc/cgfb/rzrqsj/rzrqsclssj/rzrqscmrsjtj/index.html)
  - 160 页 / 3185 条记录
  - 对应 `history_raw/`、`历史数据.json` 和 `fetch_history.py`
- 中证数据 T+1 披露；本项目只访问公开页面和公开文件。

---

## 快速开始

### 环境

- Python 3.8+（安装时勾选 **Add Python to PATH**）
- `openpyxl`（导入/看板必需）
- 仅首次或补深度历史时需要：`xlrd`、`pypdf`

```bash
pip install openpyxl
# 可选，仅深度历史抓取需要
pip install xlrd pypdf
```

### 日常更新

1. **关闭 Excel/WPS 中打开的 `template.xlsx`**（被占用时 bat 会提示并退出）。
2. 双击：

```text
更新数据看板.bat
```

它会：

```text
抓取中证「融资融券市场每日数据统计」新文件（已有日期跳过）
  → 合并进 template.xlsx「原始数据」
  → 重新生成并打开 两融每日体检看板.html
```

> 现在**只保留一个 bat**：`更新数据看板.bat`。旧的 `导入数据.bat` 已移除。

### 查看看板

双击 `两融每日体检看板.html` 即可，无需启动服务器。看板是自包含 HTML，数据已内嵌。

### 手机访问与安装（PWA）

线上地址：<https://edison19490901-netizen.github.io/twoRong/>

`docs/` 是 GitHub Pages 站点目录，`docs/index.html` 由 `dashboard.py` 在每次更新时自动重新生成（带 PWA 头）。

- **Android / Chrome**：打开网址 → 菜单「安装应用」/「添加到主屏幕」。
- **iPhone / Safari**：打开网址 → 分享 → 「添加到主屏幕」。
- 安装后从桌面图标启动，全屏运行、可离线打开；数据更新走网络优先，联网打开即为最新。
- 图标源文件为 `rong.png`，另生成 192/512 与苹果 180 尺寸。

日常更新并发布到手机：

```text
双击 更新数据看板.bat   → 生成最新看板并同步 docs/index.html
双击 发布到GitHub.bat   → 提交并推送到 GitHub，Pages 自动更新
```

### 手动/离线导入

已把 xlsx 放进 `download/` 时，也可以直接双击同一个 bat；或者在命令行：

```bash
python import_data.py template.xlsx download
```

---

## 当前数据内容

| 项目 | 数值 |
|---|---|
| 总交易日 | **3435** |
| 深度历史 | 3007（2012-09-27 ~ 2025-02-21） |
| 近期数据 | 428（2025-02-24 ~ 2026-11-25） |
| 看板最新日期 | 2026-11-25 |
| 数据区 | `template.xlsx`「原始数据」A3:S4000（上限 3998 行） |

---

## 看板功能

- 四盏状态灯 + 综合结论 + 阈值色条
- 四张趋势曲线（每张单独一行、全宽）
- 日期区间缩放：
  - 预设：全部 / 近1年 / 近6月 / 近3月 / 近1月
  - 自定义起止日期
  - 鼠标滚轮缩放
- 悬停十字线 + 数值/状态提示；键盘左右键浏览
- 历史数据表（按当前区间懒加载）
- 深色/浅色切换、手机布局

四张曲线对应字段：

| 曲线 | 模板列 | 显示 |
|---|---|---|
| ① 融资余额 | B | 亿元 |
| ② 杠杆水位 | E | ×100 成 % |
| ③ 交易热度 | I | ×100 成 % |
| ④ 安全垫 | S | ×100 成 % |

---

## 数据流

```text
中证「融资融券市场每日数据统计」
    fetch_csdata.py
        └─→ download/*.xlsx                 428 个近期交易日

中证「融资融券市场日度历史数据统计」
    fetch_history.py（仅首次/补历史）
        ├─→ history_raw/                    3185 条原始 xls/xlsx/pdf（约 405 MB）
        ├─→ 历史数据.json                   3007 个历史交易日
        ├─→ 历史数据.csv
        └─→ 历史数据_清单.json

                     ↓
              import_data.py
                     ↓
    template.xlsx「原始数据」A3:S4000        3435 个交易日
                     ↓
              dashboard.py
                     ↓
    两融每日体检看板.html 内嵌 const DASH = { dates, metrics, table }
                     ↓
              浏览器 JS 绘制曲线（可缩放）
```

**看板曲线不是直接读 download 里的 xlsx**，而是来自：

> `template.xlsx`「原始数据」A3:S4000 → `dashboard.py` → HTML 内嵌 JSON。

打开 HTML 后不再读外部文件；更新数据必须重新运行 `更新数据看板.bat` / `import_data.py`。

---

## 文件说明

| 文件/目录 | 作用 |
|---|---|
| `更新数据看板.bat` | **日常入口**：抓新数据 + 导入 + 生成/打开看板 |
| `import_data.py` | 读取 download + 历史 JSON + 模板现有行，合并写入模板 |
| `dashboard.py` | 读取模板「原始数据」，生成自包含 HTML 看板 |
| `fetch_csdata.py` | 抓近期栏目（43 页 / 428 条）到 `download/` |
| `fetch_history.py` | 抓深度历史（160 页 / 3185 条），首次/补历史用 |
| `template.xlsx` | 数据存档（3435 行）+ Excel「每日体检」备用 |
| `两融每日体检看板.html` | 主看板（3435 个交易日，可缩放） |
| `历史数据.json` | 深度历史规范化数据，供 import_data 合并 |
| `历史数据.csv` | 深度历史表格版 |
| `历史数据_清单.json` | 历史抓取状态/错误/字段覆盖 |
| `download/` | 近期 428 个 xlsx |
| `history_raw/` | 3185 条历史原始文件缓存（约 405 MB，可删） |
| `csdata_manifest.json` | 近期栏目抓取清单 |
| `使用说明.txt` | 快速使用说明 |
| `HANDOFF.md` | 技术交接文档（数据流、字段、缺口、备份） |
| `两融数据自动导入工具/` | 工具打包目录（干净模板） |
| `两融数据自动导入工具.zip` | 分发包（7 个文件，不含 3435 行数据） |

---

## 常用命令

```bash
# 日常一键更新（推荐）
# 双击 更新数据看板.bat

# 只抓近期新数据（43 页）
python fetch_csdata.py

# 只导入 download 现有文件 + 生成看板
python import_data.py template.xlsx download

# 只重新生成看板（不导入）
python dashboard.py template.xlsx 两融每日体检看板.html

# 首次/补深度历史（日常不需要）
python fetch_history.py
```

`fetch_history.py` 仅在首次使用或需要补 2012 年以来的历史时运行；日常不要重复运行，历史已入库。

---

## 数据规则

- 近期 xlsx：数据日期取文件内 **C2**；数值取 **C3:C20** 共 18 个；**与文件名无关**。
- 2025-05 有 9 个文件 C2 是 Excel 序列号（45796 等），导入时自动转日期。
- 模板「原始数据」按日期排序写入 A3:S4000：
  - A 列日期，B~S 列 18 个字段；
  - 日期已存在则跳过，不重复追加；
  - 历史数据允许部分字段为空。
- 「每日体检」公式取数区：`A3:A4000`。
- 每次保存模板前自动备份为滚动 `template.xlsx.bak`。

---

## 数据覆盖与已知缺口

- **2012-2014 老格式**没有「杠杆水位」和「个人/机构/参与交易/有负债投资者数量」细项，因此 ② 杠杆水位曲线从 2015 年才开始。
- **2015-05 ~ 2015-08** 部分 PDF 没有「平均维持担保比例」，④ 安全垫曲线在这段有断点。
- **2015-05 ~ 2015-06** 14 列版式没有「有负债投资者数量」。
- **2014-12-10、2014-12-16**（数据日期）：官网对应的 12-11、12-17 两个 xls 是 404，原始文件缺失。
- 2012-2013 周末/节假日占位行已剔除；2012-12-09 周日占位行已剔除。
- 2023-10-06 是国庆假期，不是交易日。
- 2019 年 1 个 xlsx、2 个 PDF 解析失败，但同日有其他来源，已补齐。
- 8 个 docx/doc 未解析，但对应日期都已被 PDF/xlsx 覆盖。
- 其余年份/字段完整。

---

## 常见问题

**Q：现在到底用哪个 bat？**  
A：只用 `更新数据看板.bat`；`导入数据.bat` 已删除。

**Q：这个 bat 会把新数据写进 `template.xlsx` 吗？**  
A：会。新日期会按日期排序写入「原始数据」A3:S4000，并保存模板；已有日期跳过。

**Q：为什么运行后看板没变化？**  
A：看板是生成时把数据内嵌进 HTML 的；如果没有新数据，模板不会重写，但看板会重新生成一次。若确实有新文件，请确认 `template.xlsx` 没被 Excel/WPS 占用。

**Q：为什么有的曲线中间断了？**  
A：源数据缺少对应字段。2012-2014 缺杠杆水位；2015 年 5-8 月缺维保比例；明细见「已知缺口」。

**Q：还需要下载历史数据吗？**  
A：不需要。2012 年以来的历史已在 `template.xlsx` / `历史数据.json`；`fetch_history.py` 只在首次或补历史时运行。

**Q：看板数据来自哪个文件？**  
A：`template.xlsx` 的「原始数据」A3:S4000；最终由 `dashboard.py` 内嵌到 `两融每日体检看板.html`。

**Q：模板被 Excel/WPS 占用怎么办？**  
A：关闭 Excel/WPS 后重新运行 bat；bat 会检测 `~$template.xlsx` 并提示。

**Q：如何恢复旧数据？**  
A：关闭 Excel/WPS，把对应 `.bak` 复制回 `template.xlsx`。备份见下。

**Q：`history_raw/` 可以删吗？**  
A：可以。约 405 MB，只用于重新生成历史；`历史数据.json` / `.csv` 和模板已保留历史数据。

**Q：数据区满了怎么办？**  
A：当前上限 3998 个交易日（3435 条），写满后需扩大 `template.xlsx` 数据区并同步 `每日体检` 公式的 `A3:A4000`。

---

## 备份

| 备份 | 内容 |
|---|---|
| `template.xlsx.bak` | 每次保存前的滚动备份 |
| `template.xlsx.before-4000-20261126.bak` | 扩到 4000 行前的 428 行版本 |
| `template.xlsx.before-expand-20261126.bak` | 最早 10 行版本 |
| `template.xlsx.20261126-pre-fix.bak` | 最初修复前版本 |
| `两融数据自动导入工具/*.bak` | 包内模板扩展前备份 |

---

## 分发包

`两融数据自动导入工具.zip` 是**干净的工具体**（7 个文件）：

- `更新数据看板.bat`
- `import_data.py`
- `dashboard.py`
- `fetch_csdata.py`
- `fetch_history.py`
- `两融每日体检模板.xlsx`（4000 行干净模板）
- `使用说明.txt`

它**不包含**当前 3435 行数据、`download/`、`history_raw/`、`历史数据.json`。完整数据在项目根目录。

---

## 免责声明

本工具仅用于公开数据的整理、存档和规则化观察，不构成任何投资建议。数据以中证数据官网为准。
