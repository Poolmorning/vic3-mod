#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""V3 Statistical Yearbook - export logs/debug.log to Excel.

The mod writes one line per recorded year into Victoria 3's logs/debug.log when
you take the "Export Statistics to Log" decision in game. Each such line starts
with "V3S;" and looks like (v0.3.1 format, 12 numeric columns):

    V3S;1836;5;428;22690829;550000;34586675;0.6;11.1;0.484;0.0;0.0;12;1923;France

Columns after the year, in order:
    rank;pr;gdp;fgdp;pop;gdppc;sol;lit;rad;loy;fin;bld;country_name
(GDP growth is computed from GDP when building the workbook.)

Each click of the export decision first writes a batch marker line:
    V3SB;<in-game date>
and then the V3S; year lines of that export. By default this script reads only
the LAST batch, so reloading an older save and exporting again cannot mix two
saves together. Use --batch merge for the old "last line per year" behaviour.
A timestamped copy of every generated workbook is kept next to it unless
--no-archive is given.

Older layouts in the same log are still understood:
    v0.3.0: 15 numeric columns (gdp;gdppc;pop;lit;sol;leg;pr;rad;loy;inf;army;bld;fin;rank;fgdp)
    v0.2.x: 14 numeric columns (gdp;gdppc;pop;lit;sol;leg;pr;gold;rad;loy;inf;tech;army;bld)

Run this script after clicking the export decision:

    python tools/export_stats.py                      (from the mod folder)
    python tools/export_stats.py --log "D:/Documents/Paradox Interactive/Victoria 3/logs/debug.log"

It produces (in this tools folder, unless --out / --csv are given):
    v3_stats_export.xlsx   (needs openpyxl; falls back to CSV only if missing)
    v3_stats_export.csv
"""
from __future__ import annotations

import argparse
import csv
import datetime
import os
import re
import shutil
import sys
from pathlib import Path

MARKER = "V3S;"
BATCH_MARKER = "V3SB;"
NUM_FIELDS = 12
FIELD_KEYS = ["rank", "pr", "gdp", "fgdp", "pop", "gdppc", "sol", "lit", "rad", "loy", "fin", "bld"]
DECIMALS = [0, 0, 0, 0, 0, 1, 1, 3, 3, 3, 0, 0]

# layout index maps: new index -> index in that layout's numeric list
MAP_V030 = {0: 13, 1: 6, 2: 0, 3: 14, 4: 2, 5: 1, 6: 4, 7: 3, 8: 7, 9: 8, 10: 12, 11: 11}
MAP_V02 = {1: 6, 2: 0, 4: 2, 5: 1, 6: 4, 7: 3, 8: 8, 9: 9, 11: 13}

HEADERS = [
    "年份",
    "国家排名",
    "威望",
    "GDP",
    "GDP增速",
    "健康赤字上限",
    "健康赤字下限",
    "国外GDP",
    "人口",
    "人均GDP",
    "生活水平",
    "识字率",
    "激进派比例",
    "忠诚派比例",
    "金融区+公司总部等级",
    "建筑等级",
    "国家",
]
# Health-deficit band = weekly GDP * these rates (the game's GDP value is weekly GDP).
HEALTH_CAP_RATE = 0.003
HEALTH_FLOOR_RATE = 0.002
RAW_HEADERS = [
    "年份",
    "国家排名",
    "威望",
    "GDP",
    "国外GDP",
    "人口",
    "人均GDP",
    "生活水平",
    "识字率",
    "激进派比例",
    "忠诚派比例",
    "金融区+公司总部等级",
    "建筑等级",
    "国家",
]
# indexes into the 12-value list shown as K/M/B text on the main sheet
DISPLAY_KMB_IDX = (2, 3, 4)  # gdp, foreign-owned GDP, pop
# percent-style columns in the 12-value list (lit, radical, loyalist)
PERCENT_COLS = (7, 8, 9)

NUMBER_FORMATS = {
    2: '"#"0',      # 国家排名
    3: "0",         # 威望
    5: "0.0%",      # GDP增速
    10: "#,##0.0",  # 人均GDP
    11: "0.0",      # 生活水平
    12: "0.0%",     # 识字率
    13: "0.0%",     # 激进派比例
    14: "0.0%",     # 忠诚派比例
    15: "0",        # 金融区+公司总部等级
    16: "0",        # 建筑等级
}
RAW_FORMATS = {
    2: '"#"0',      # 国家排名
    3: "0",         # 威望
    4: "#,##0",     # GDP
    5: "#,##0",     # 国外GDP
    6: "#,##0",     # 人口
    7: "#,##0.0",   # 人均GDP
    8: "0.0",       # 生活水平
    9: "0.0%",      # 识字率
    10: "0.0%",     # 激进派比例
    11: "0.0%",     # 忠诚派比例
    12: "#,##0",    # 金融区+公司总部等级
    13: "#,##0",    # 建筑等级
}
COLUMN_WIDTHS = {
    1: 8,
    2: 10,
    3: 8,
    4: 12,
    5: 10,
    6: 12,
    7: 12,
    8: 12,
    9: 12,
    10: 12,
    11: 10,
    12: 10,
    13: 11,
    14: 11,
    15: 20,
    16: 10,
    17: 22,
}
# (chart title, column in 原始数据 sheet, anchor on 走势图 sheet)
CHARTS = [
    ("GDP", 4, "A1"),
    ("人均GDP", 7, "A18"),
    ("人口", 6, "A35"),
    ("识字率", 9, "A52"),
    ("平均生活水平", 8, "A69"),
]


def format_kmb(value) -> str:
    """1000 -> 1K, 1000K -> 1M, 1000M -> 1B (up to two decimals, trimmed)."""
    if value is None:
        return ""
    try:
        v = float(value)
    except (TypeError, ValueError):
        return ""
    sign = "-" if v < 0 else ""
    a = abs(v)
    units = [(1e3, "K"), (1e6, "M"), (1e9, "B"), (1e12, "T")]
    for idx in range(len(units) - 1, -1, -1):
        div, suffix = units[idx]
        if a >= div:
            s = f"{a / div:.2f}".rstrip("0").rstrip(".")
            if float(s) >= 1000 and idx + 1 < len(units):
                div2, suffix2 = units[idx + 1]
                s2 = f"{a / div2:.2f}".rstrip("0").rstrip(".")
                return sign + s2 + suffix2
            return sign + s + suffix
    s = f"{a:.2f}".rstrip("0").rstrip(".")
    return sign + (s or "0")


def documents_dirs() -> list[Path]:
    """Windows' real Documents folder, which users often move off C:\\Users."""
    dirs: list[Path] = []
    if os.name == "nt":
        try:
            import winreg

            key = r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as k:
                raw, _ = winreg.QueryValueEx(k, "Personal")
                dirs.append(Path(os.path.expandvars(raw)))
        except OSError:
            pass
    home = Path.home()
    dirs += [
        home / "Documents",
        home / "OneDrive" / "Documents",
        home / "OneDrive" / "文档",
    ]
    if os.environ.get("OneDrive"):
        dirs.append(Path(os.environ["OneDrive"]) / "Documents")
    return dirs


def log_candidates() -> list[Path]:
    """Plausible debug.log locations, most likely first."""
    home = Path.home()
    cands: list[Path] = []
    for docs in documents_dirs():
        cands.append(docs / "Paradox Interactive" / "Victoria 3" / "logs" / "debug.log")
    userprofile = os.environ.get("USERPROFILE")
    if userprofile:
        cands.append(
            Path(userprofile) / "Documents" / "Paradox Interactive" / "Victoria 3" / "logs" / "debug.log"
        )
    # Linux / Steam Proton-ish layout
    cands.append(home / ".local" / "share" / "Paradox Interactive" / "Victoria 3" / "logs" / "debug.log")
    # remove duplicates, keep order
    seen = set()
    out = []
    for c in cands:
        key = str(c).lower()
        if key not in seen and c.is_file():
            seen.add(key)
            out.append(c)
    return out


def parse_number(text: str):
    s = text.strip().replace("\u00a0", "").replace(" ", "")
    if not s:
        return None
    neg = s.startswith("-")
    if s[0] in "+-":
        s = s[1:]
    if "," in s and "." in s:
        s = s.replace(",", "")  # 1,234.5 -> 1234.5
    elif "," in s:
        if re.fullmatch(r"\d{1,3}(,\d{3})+", s):
            s = s.replace(",", "")  # 1,234,567 -> 1234567
        else:
            s = s.replace(",", ".")  # 0,412 -> 0.412
    try:
        v = float(s)
    except ValueError:
        return None
    return -v if neg else v


def parse_record_line(line: str):
    """Parse one V3S; year line -> (year, {"values": [...], "name": str}) or None."""
    i = line.find(MARKER)
    if i < 0:
        return None
    tokens = line[i:].rstrip("\r\n").split(";")
    if len(tokens) < 4:
        return None
    year_tok = tokens[1].strip()
    if not re.fullmatch(r"\d{4}", year_tok):
        return None
    # count leading numeric fields after the year (country names are not numeric)
    nums = []
    for t in tokens[2:]:
        v = parse_number(t)
        if v is None:
            break
        nums.append(v)
    n = len(nums)
    if n == NUM_FIELDS:
        values = nums
    elif n == 15:  # v0.3.0 layout
        values = [None] * NUM_FIELDS
        for new_i, src_i in MAP_V030.items():
            values[new_i] = nums[src_i]
    elif n == 14:  # v0.2.x layout
        values = [None] * NUM_FIELDS
        for new_i, src_i in MAP_V02.items():
            values[new_i] = nums[src_i]
    else:
        return None
    if values[2] is None:  # GDP missing
        return None
    name = ";".join(tokens[2 + n :]).strip()
    return int(year_tok), {"values": values, "name": name}


def parse_log(path: Path):
    """Read debug.log into export batches.

    Returns (batches, legacy):
      batches: list of {"label": str, "records": {year: {...}}} in file order.
               Every V3SB;<info> line starts a new batch.
      legacy:  V3S; records that were not inside any batch (old mod versions,
               or lines written before the first batch marker).
    """
    batches: list[dict] = []
    legacy: dict[int, dict] = {}
    current = None
    with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
        for line in f:
            if BATCH_MARKER in line:
                j = line.find(BATCH_MARKER)
                label = line[j + len(BATCH_MARKER):].rstrip("\r\n").strip()
                current = {"label": label, "records": {}}
                batches.append(current)
                continue
            rec = parse_record_line(line)
            if rec is None:
                continue
            year, data = rec
            if current is not None:
                current["records"][year] = data
            else:
                legacy[year] = data
    return batches, legacy


def normalize(values: list) -> list:
    """Percent-style columns: store as fraction 0-1 so Excel can show a % format."""
    out = list(values)
    for idx in PERCENT_COLS:
        v = out[idx]
        if v is None:
            continue
        out[idx] = v / 100.0 if v > 1.5 else v
    return out


def growth_rates(records: dict[int, dict]) -> dict[int, float | None]:
    """GDP growth of each recorded year relative to the previous recorded year."""
    out: dict[int, float | None] = {}
    prev = None
    for y in sorted(records):
        g = records[y]["values"][2]
        if prev not in (None, 0) and g is not None:
            out[y] = g / prev - 1.0
        else:
            out[y] = None
        if g is not None:
            prev = g
    return out


def _plain_cell(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return int(v)
    return v


def write_csv(records: dict, growth: dict, path: Path):
    years = sorted(records)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(HEADERS)
        for y in years:
            rec = records[y]
            vals = normalize(rec["values"])
            cells = []
            for idx, v in enumerate(vals):
                if idx in DISPLAY_KMB_IDX:
                    cells.append(format_kmb(v))
                else:
                    cells.append(_plain_cell(v))
            g = growth.get(y)
            growth_cell = "" if g is None else round(g, 4)
            gdp_raw = rec["values"][2]
            cap_cell = format_kmb(gdp_raw * HEALTH_CAP_RATE) if gdp_raw is not None else ""
            floor_cell = format_kmb(gdp_raw * HEALTH_FLOOR_RATE) if gdp_raw is not None else ""
            # 年份 国家排名 威望 GDP GDP增速 健康赤字上限 健康赤字下限 国外GDP 人口 人均GDP ... 国家
            row = [y, cells[0], cells[1], cells[2], growth_cell, cap_cell, floor_cell, cells[3], cells[4]] + cells[5:] + [rec["name"]]
            w.writerow(row)


def write_xlsx(records: dict, growth: dict, path: Path) -> bool:
    try:
        from openpyxl import Workbook
        from openpyxl.chart import LineChart, Reference
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        return False

    years = sorted(records)
    wb = Workbook()
    ws = wb.active
    ws.title = "年度数据"

    header_fill = PatternFill("solid", fgColor="1F3864")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col, title in enumerate(HEADERS, start=1):
        c = ws.cell(row=1, column=col, value=title)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")

    for r, y in enumerate(years, start=2):
        rec = records[y]
        vals = normalize(rec["values"])
        gdp_raw = rec["values"][2]
        cap_val = gdp_raw * HEALTH_CAP_RATE if gdp_raw is not None else None
        floor_val = gdp_raw * HEALTH_FLOOR_RATE if gdp_raw is not None else None
        ws.cell(row=r, column=1, value=y)
        ws.cell(row=r, column=2, value=vals[0])                          # 国家排名
        ws.cell(row=r, column=3, value=vals[1])                          # 威望
        ws.cell(row=r, column=4, value=format_kmb(vals[2]))              # GDP (K/M/B text)
        gcell = ws.cell(row=r, column=5, value=growth.get(y))            # GDP增速
        gcell.number_format = NUMBER_FORMATS[5]
        ws.cell(row=r, column=6, value=format_kmb(cap_val))              # 健康赤字上限 = 周千分之3 GDP
        ws.cell(row=r, column=7, value=format_kmb(floor_val))            # 健康赤字下限 = 周千分之2 GDP
        ws.cell(row=r, column=8, value=format_kmb(vals[3]))              # 国外GDP (K/M/B text)
        ws.cell(row=r, column=9, value=format_kmb(vals[4]))              # 人口 (K/M/B text)
        for col in range(10, 17):
            cell = ws.cell(row=r, column=col, value=vals[col - 5])
            fmt = NUMBER_FORMATS.get(col)
            if fmt:
                cell.number_format = fmt
        for col in (2, 3):
            fmt = NUMBER_FORMATS.get(col)
            if fmt:
                ws.cell(row=r, column=col).number_format = fmt
        ws.cell(row=r, column=17, value=rec["name"])

    last_row = max(2, len(years) + 1)
    for col in range(1, 18):
        ws.column_dimensions[get_column_letter(col)].width = COLUMN_WIDTHS.get(col, 12)
    for row in ws.iter_rows(min_row=1, max_row=last_row, min_col=1, max_col=17):
        for cell in row:
            cell.border = border
            if cell.column == 17:
                cell.alignment = Alignment(horizontal="center")
            elif cell.column in (4, 6, 7, 8, 9):
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(horizontal="center" if cell.column == 1 else "right")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:Q{last_row}"

    # ---------------- charts sheet + raw numeric sheet
    ws2 = wb.create_sheet("走势图")
    raw = wb.create_sheet("原始数据")
    for col, title in enumerate(RAW_HEADERS, start=1):
        c = raw.cell(row=1, column=col, value=title)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
    for r, y in enumerate(years, start=2):
        rec = records[y]
        vals = normalize(rec["values"])
        raw.cell(row=r, column=1, value=y)
        for col in range(2, 14):
            c = raw.cell(row=r, column=col, value=vals[col - 2])
            fmt = RAW_FORMATS.get(col)
            if fmt:
                c.number_format = fmt
        raw.cell(row=r, column=14, value=rec["name"])
    raw.freeze_panes = "A2"
    for col in range(1, 15):
        raw.column_dimensions[get_column_letter(col)].width = 14

    if len(years) >= 2:
        for title, col_idx, anchor in CHARTS:
            ch = LineChart()
            ch.title = title
            ch.height = 8.5
            ch.width = 17
            ch.style = 12
            data = Reference(raw, min_col=col_idx, min_row=1, max_row=last_row, max_col=col_idx)
            cats = Reference(raw, min_col=1, min_row=2, max_row=last_row)
            ch.add_data(data, titles_from_data=True)
            ch.set_categories(cats)
            ch.x_axis.title = "年份"
            ch.y_axis.title = title
            ws2.add_chart(ch, anchor)
    else:
        ws2["A1"] = "只有 1 个年份的数据，不足以绘制趋势图。至少需要 2 年的记录。"

    wb.save(path)
    return True


def archive_path_for(path: Path) -> Path:
    """A unique timestamped sibling path for keeping a history copy of the workbook."""
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    cand = path.with_name(f"{path.stem}_{stamp}{path.suffix}")
    n = 2
    while cand.exists():
        cand = path.with_name(f"{path.stem}_{stamp}-{n}{path.suffix}")
        n += 1
    return cand


def main() -> int:
    here = Path(__file__).resolve().parent
    ap = argparse.ArgumentParser(
        description="把维多利亚 3 mod《V3 统计年鉴》写入 logs/debug.log 的 V3S 数据行导出成 Excel。"
    )
    ap.add_argument("--log", help="debug.log 的完整路径（默认自动在文档目录里找）")
    ap.add_argument("--out", default=str(here / "v3_stats_export.xlsx"), help="输出的 xlsx 路径")
    ap.add_argument("--csv", default=str(here / "v3_stats_export.csv"), help="输出的 csv 路径")
    ap.add_argument(
        "--batch",
        choices=("latest", "merge"),
        default="latest",
        help="latest（默认）：只读最后一次导出批次，避免多个存档混在一起；merge：合并所有批次（每年取最后出现的记录）",
    )
    ap.add_argument("--no-archive", action="store_true", help="不另存带时间戳的历史 Excel 副本（默认会保留）")
    args = ap.parse_args()

    if args.log:
        log_path = Path(args.log)
        if not log_path.is_file():
            print(f"[错误] 找不到日志文件：{log_path}", file=sys.stderr)
            return 2
    else:
        cands = log_candidates()
        if not cands:
            print(
                "[错误] 没找到 Victoria 3 的 debug.log。\n"
                "  - 先在游戏里点击决议「导出统计数据到日志」（日志窗口 → 决议，默认快捷键 F12）\n"
                "  - 确认游戏至少运行过一次；日志通常在：\n"
                "    文档\\Paradox Interactive\\Victoria 3\\logs\\debug.log\n"
                "  - 或用 --log 手动指定路径。",
                file=sys.stderr,
            )
            return 2
        log_path = cands[0]
        print(f"[信息] 使用日志：{log_path}")

    batches, legacy = parse_log(log_path)
    if batches:
        if args.batch == "merge":
            records = dict(legacy)
            for b in batches:
                records.update(b["records"])
            print(f"[信息] 合并 {len(batches)} 个导出批次（--batch merge：同一年份以最后出现的记录为准）")
        else:
            last = batches[-1]
            records = dict(last["records"])
            label = f"（{last['label']}）" if last.get("label") else ""
            print(f"[信息] 使用最后一次导出批次{label}：共发现 {len(batches)} 个批次，已忽略之前 {len(batches) - 1} 个")
    else:
        records = dict(legacy)
        if records:
            print("[信息] 日志里没有批次标记（旧版 mod 写入或旧日志行），按每年最后一条 V3S; 行读取")
    if not records:
        extra = "\n  注意：日志里有批次标记，但最后一次导出没有写入任何年份记录；请在游戏里重新点一次「导出统计数据到日志」。" if batches else ""
        print(
            "[错误] 在日志里没有找到可用的 V3S; 导出行。\n"
            "  请在游戏内打开「日志」窗口 → 「决议」标签（默认 F12）→ 点击「导出统计数据到日志」，\n"
            "  然后重新运行本脚本。若仍为空，请确认 mod 已启用、且游戏是以正常方式写入日志。" + extra,
            file=sys.stderr,
        )
        return 3

    growth = growth_rates(records)
    years = sorted(records)
    print(f"[信息] 找到 {len(years)} 个年份：{years[0]} - {years[-1]}")

    csv_path = Path(args.csv)
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    write_csv(records, growth, csv_path)
    print(f"[完成] CSV 已写入：{csv_path}")

    xlsx_path = Path(args.out)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    if write_xlsx(records, growth, xlsx_path):
        print(f"[完成] Excel 已写入：{xlsx_path}")
        if not args.no_archive:
            archive = archive_path_for(xlsx_path)
            try:
                shutil.copy2(xlsx_path, archive)
                print(f"[完成] 已保留历史副本：{archive}")
            except OSError as exc:
                print(f"[提示] 历史副本保存失败：{exc}")
    else:
        print(
            "[提示] 未安装 openpyxl，跳过 xlsx，只生成了 CSV。\n"
            "       安装后才能生成带图表和格式的 Excel：pip install openpyxl"
        )
    return 0


if __name__ == "__main__":
    sys.exit(main())
