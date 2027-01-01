#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""V3 Statistical Yearbook - export logs/debug.log to Excel.

The mod writes one line per recorded year into Victoria 3's logs/debug.log when
you take the "Export Statistics to Log" decision in game. Each such line starts
with "V3S;" and looks like:

    V3S;1836;12345678;4.5;21000000;0.412;12.3;55;120;-150000;0.12;0.08;0.0;42;60;150;Prussia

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
import os
import re
import sys
from pathlib import Path

MARKER = "V3S;"

# order of the 14 numeric columns that follow the year
DECIMALS = [0, 1, 0, 3, 1, 0, 0, 0, 3, 3, 1, 0, 0, 0]
HEADERS = [
    "年份",
    "GDP",
    "人均GDP",
    "人口",
    "识字率",
    "平均生活水平",
    "合法性",
    "威望",
    "国库黄金",
    "激进派比例",
    "忠诚派比例",
    "恶名",
    "已研究科技",
    "陆军营数",
    "建筑等级",
    "国家",
]
# 1-based Excel column index -> number format
NUMBER_FORMATS = {
    2: "#,##0",
    3: "#,##0.0",
    4: "#,##0",
    5: "0.0%",
    6: "0.0",
    7: "0",
    8: "0",
    9: "#,##0",
    10: "0.0%",
    11: "0.0%",
    12: "0.0",
    13: "0",
    14: "0",
    15: "0",
}
COLUMN_WIDTHS = {
    1: 8,
    2: 14,
    3: 12,
    4: 14,
    5: 10,
    6: 12,
    7: 8,
    8: 8,
    9: 12,
    10: 11,
    11: 11,
    12: 8,
    13: 10,
    14: 10,
    15: 10,
    16: 22,
}
# percent-style columns: raw value may be a 0-1 fraction or already 0-100
PERCENT_COLS = (3, 8, 9)  # 0-based index into the numbers list: lit, rad, loy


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


def parse_log(path: Path) -> dict[int, dict]:
    """Return {year: {"values": [...], "name": str}} taking the LAST line per year."""
    records: dict[int, dict] = {}
    n = len(DECIMALS)
    with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
        for line in f:
            i = line.find(MARKER)
            if i < 0:
                continue
            tokens = line[i:].rstrip("\r\n").split(";")
            if len(tokens) < 3 + n:
                continue
            year_tok = tokens[1].strip()
            if not re.fullmatch(r"\d{4}", year_tok):
                continue
            raw = tokens[2 : 2 + n]
            values = [parse_number(t) for t in raw]
            if values[0] is None:
                continue
            name = ";".join(tokens[2 + n :]).strip()
            records[int(year_tok)] = {"values": values, "name": name}
    return records


def normalize(values: list):
    """Percent-style columns: store as fraction 0-1 so Excel can show a % format."""
    out = list(values)
    for idx in PERCENT_COLS:
        v = out[idx]
        if v is None:
            continue
        out[idx] = v / 100.0 if v > 1.5 else v
    return out


def write_csv(records: dict, path: Path):
    years = sorted(records)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(HEADERS)
        for y in years:
            rec = records[y]
            vals = normalize(rec["values"])
            cells = []
            for v in vals:
                if v is None:
                    cells.append("")
                elif isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
                    cells.append(int(v))
                else:
                    cells.append(v)
            row = [y] + cells + [rec["name"]]
            w.writerow(row)


def write_xlsx(records: dict, path: Path) -> bool:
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
        ws.cell(row=r, column=1, value=y)
        for col in range(2, 16):
            v = vals[col - 2]
            cell = ws.cell(row=r, column=col, value=v if v is not None else None)
            fmt = NUMBER_FORMATS.get(col)
            if fmt:
                cell.number_format = fmt
        ws.cell(row=r, column=16, value=rec["name"])

    last_row = max(2, len(years) + 1)
    for col in range(1, 17):
        ws.column_dimensions[get_column_letter(col)].width = COLUMN_WIDTHS.get(col, 12)
    for row in ws.iter_rows(min_row=1, max_row=last_row, min_col=1, max_col=16):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(horizontal="center" if cell.column <= 1 or cell.column > 15 else "right")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:P{last_row}"

    # ---------------- charts sheet
    ws2 = wb.create_sheet("走势图")
    chart_specs = [
        ("GDP", 2, "A1"),
        ("人均GDP", 3, "A18"),
        ("人口", 4, "A35"),
        ("识字率", 5, "A52"),
        ("平均生活水平", 6, "A69"),
    ]
    if len(years) >= 2:
        for title, col_idx, anchor in chart_specs:
            ch = LineChart()
            ch.title = title
            ch.height = 8.5
            ch.width = 17
            ch.style = 12
            data = Reference(ws, min_col=col_idx, min_row=1, max_row=last_row, max_col=col_idx)
            cats = Reference(ws, min_col=1, min_row=2, max_row=last_row)
            ch.add_data(data, titles_from_data=True)
            ch.set_categories(cats)
            ch.x_axis.title = "年份"
            ch.y_axis.title = title
            ws2.add_chart(ch, anchor)
    else:
        ws2["A1"] = "只有 1 个年份的数据，不足以绘制趋势图。至少需要 2 年的记录。"

    wb.save(path)
    return True


def main() -> int:
    here = Path(__file__).resolve().parent
    ap = argparse.ArgumentParser(
        description="把维多利亚 3 mod《V3 统计年鉴》写入 logs/debug.log 的 V3S 数据行导出成 Excel。"
    )
    ap.add_argument("--log", help="debug.log 的完整路径（默认自动在文档目录里找）")
    ap.add_argument("--out", default=str(here / "v3_stats_export.xlsx"), help="输出的 xlsx 路径")
    ap.add_argument("--csv", default=str(here / "v3_stats_export.csv"), help="输出的 csv 路径")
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

    records = parse_log(log_path)
    if not records:
        print(
            "[错误] 在日志里没有找到 V3S; 开头的导出行。\n"
            "  请在游戏内打开「日志」窗口 → 「决议」标签（默认 F12）→ 点击「导出统计数据到日志」，\n"
            "  然后重新运行本脚本。若仍为空，请确认 mod 已启用、且游戏是以正常方式写入日志。",
            file=sys.stderr,
        )
        return 3

    years = sorted(records)
    print(f"[信息] 找到 {len(years)} 个年份：{years[0]} - {years[-1]}")

    csv_path = Path(args.csv)
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    write_csv(records, csv_path)
    print(f"[完成] CSV 已写入：{csv_path}")

    xlsx_path = Path(args.out)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    if write_xlsx(records, xlsx_path):
        print(f"[完成] Excel 已写入：{xlsx_path}")
    else:
        print(
            "[提示] 未安装 openpyxl，跳过 xlsx，只生成了 CSV。\n"
            "       安装后才能生成带图表和格式的 Excel：pip install openpyxl"
        )
    return 0


if __name__ == "__main__":
    sys.exit(main())
