#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
build_workbook.py — 从 data/raw 的四个 CSV 一条命令重建《中美利率与CPI四曲线.xlsx》。

用法（项目根目录下）:
    uv run --with openpyxl --with pywin32 python scripts/build_workbook.py
    uv run --with openpyxl --with pywin32 python scripts/build_workbook.py \
        --data-dir <别的数据目录> --out <别的输出文件>

依赖: openpyxl（数据表/公式/样式）、pywin32 + 本机 Excel（图表、定义名称、
复选框与最终保存——成品由 Excel 原生写出，图表对象模型为原生 XML）。

机制速览:
    数据  数据表（一行一月，追加行即自动延伸）
    计算  隐藏表：每列末行(MATCH)、区间换算(sRow/eRow)、显隐折叠行
    总览  首屏：标题/最新读数/区间控件/显隐复选框/四曲线图
    说明  口径、来源、加数步骤
    图表 5 个 sheet 级定义名称(chtX/chtCNRate/chtCNCPI/chtUSFF/chtUSCPI)
    = INDEX(...)区间；空值 DisplayBlanksAs=gap（断线，不掉 0）。

作者: 王洪峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import hashlib
import json
import os
import sys

AUTHOR = "王洪峰 <wanghongfeng@mozihealthcare.cn>"

# ---------------------------------------------------------------- 设计令牌
# 依据 docs/DESIGN.md（ui-ux-pro-max 检索 + 对比度实测）：
# 国家=色相（中国暖、美国冷），指标=线型（利率实线、CPI 虚线）。
THEME = {
    "font": "微软雅黑",
    "series": [
        # (显示名, 名称, 颜色, 是否虚线)
        ("中国利率", "chtCNRate", "C2410C", False),
        ("中国CPI同比", "chtCNCPI", "B7791F", True),
        ("美国联邦基金利率", "chtUSFF", "1D4ED8", False),
        ("美国CPI同比", "chtUSCPI", "0369A1", True),
    ],
    "ink_title": "1F2937",
    "ink_body": "374151",
    "ink_caption": "6B7280",
    "axis_text": "475569",
    "axis_line": "CBD5E1",
    "grid": "E5E7EB",
    "border": "E2E8F0",
    "header_fill": "F1F5F9",
    "line_weight": 2.25,
    "chart_h_pt": 345.0,
    "x_label_fmt": "yyyy\\-mm",
}

SHEET_ORDER = ["总览", "数据", "说明", "计算"]


# ---------------------------------------------------------------- 数据读取
def read_monthly(path: str, value_col: str) -> dict[str, float | None]:
    out: dict[str, float | None] = {}
    with open(path, newline="", encoding="utf-8") as f:
        rd = csv.reader(f)
        header = next(rd)
        if header[:2] != ["date", value_col]:
            sys.exit(f"[数据契约] {path} 表头应为 date,{value_col}，实际 {header}")
        for row in rd:
            if not row or not row[0].strip():
                continue
            d = row[0].strip()
            v = row[1].strip() if len(row) > 1 else ""
            out[d] = float(v) if v else None
    return out


def read_cn_changes(path: str) -> list[tuple[dt.date, float, str, str]]:
    rows: list[tuple[dt.date, float, str, str]] = []
    with open(path, newline="", encoding="utf-8") as f:
        rd = csv.reader(f)
        header = next(rd)
        if header != ["effective_date", "rate", "instrument", "note"]:
            sys.exit(f"[数据契约] {path} 表头应为 effective_date,rate,instrument,note，实际 {header}")
        for row in rd:
            if not row or not row[0].strip():
                continue
            d = dt.date.fromisoformat(row[0].strip())
            rows.append((d, float(row[1].strip()), row[2].strip(), row[3].strip()))
    rows.sort(key=lambda r: r[0])
    return rows


def expand_rate_monthly(changes, months: list[dt.date]) -> list[float | None]:
    """按月取「当月最后一个自然日时生效的值」＝生效日 ≤ 月末的最后一条。"""
    vals: list[float | None] = []
    for m in months:
        eom = (dt.date(m.year + (m.month // 12), m.month % 12 + 1, 1) - dt.timedelta(days=1))
        cur = None
        for eff, rate, _i, _n in changes:
            if eff <= eom:
                cur = rate
            else:
                break
        vals.append(cur)
    return vals


def load_all(data_dir: str) -> dict:
    files = {
        "us_ff": "us_fedfunds_monthly.csv",
        "us_cpi": "us_cpi_yoy.csv",
        "cn_cpi": "cn_cpi_yoy.csv",
        "cn_rate_changes": "cn_policy_rate_changes.csv",
    }
    missing = [f for f in files.values() if not os.path.exists(os.path.join(data_dir, f))]
    if missing:
        sys.exit(
            "[缺少输入] 数据目录 %s 缺少: %s\n中国数据尚未落盘时，请先用占位数据目录"
            "（如 scratch）开发，切勿把占位数据写到正式成品路径。" % (data_dir, ", ".join(missing))
        )
    us_ff = read_monthly(os.path.join(data_dir, files["us_ff"]), "rate")
    us_cpi = read_monthly(os.path.join(data_dir, files["us_cpi"]), "yoy")
    cn_cpi = read_monthly(os.path.join(data_dir, files["cn_cpi"]), "yoy")
    changes = read_cn_changes(os.path.join(data_dir, files["cn_rate_changes"]))

    def month_keys(d: dict) -> list[dt.date]:
        return [dt.date.fromisoformat(k) for k in d]

    start = dt.date(1990, 1, 1)
    all_m: set[dt.date] = set()
    for series in (us_ff, us_cpi, cn_cpi):
        for d in month_keys(series):
            if d >= start:
                all_m.add(d)
    months = sorted(all_m)
    # R1：1990-01 起连续无缺月
    for a, b in zip(months, months[1:]):
        expected = (dt.date(a.year + (a.month // 12), a.month % 12 + 1, 1))
        if b != expected:
            sys.exit(f"[连续性] 月度序列在 {a} 与 {b} 之间出现缺口")

    def pick(d: dict, m: dt.date) -> float | None:
        return d.get(m.isoformat())

    cn_rate = expand_rate_monthly(changes, months)
    table = {
        "months": months,
        "cn_rate": cn_rate,
        "cn_cpi": [pick(cn_cpi, m) for m in months],
        "us_ff": [pick(us_ff, m) for m in months],
        "us_cpi": [pick(us_cpi, m) for m in months],
    }
    return table


# ---------------------------------------------------------------- openpyxl 阶段
def build_python_phase(out_path: str, data: dict) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.properties import PageSetupProperties

    T = THEME
    months = data["months"]

    wb = Workbook()
    wsV = wb.active
    assert wsV is not None
    wsV.title = "总览"
    wsD = wb.create_sheet("数据")
    wsS = wb.create_sheet("说明")
    wsC = wb.create_sheet("计算")
    assert wb.sheetnames == SHEET_ORDER, wb.sheetnames

    # A8 分段标注：中国 CPI 列头批注（1998-01 起统计局 / 1990-01~1997-12 IMF 推算）
    from openpyxl.comments import Comment
    _cpi_note = Comment(
        "中国CPI同比 来源分段：1998-01 起为国家统计局月度库值；"
        "1990-01 至 1997-12 为 IMF（IFS）月度同比（推算值，与官方值不同源）。"
        "详见「说明」表。",
        AUTHOR,
    )
    _cpi_note.width, _cpi_note.height = 260, 110

    wb.properties.creator = AUTHOR
    wb.properties.lastModifiedBy = AUTHOR
    wb.properties.title = "中美利率与CPI四曲线"
    wb.properties.description = "1990 至今中国利率/中国CPI/美国联邦基金利率/美国CPI 月度四曲线"
    wb.calculation.fullCalcOnLoad = True

    thin = Side(style="thin", color=T["border"])
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    underline = Border(bottom=Side(style="thin", color="D9DEE5"))

    def fill(hexcolor: str) -> PatternFill:
        return PatternFill("solid", fgColor=hexcolor)

    def tint(hexcolor: str, frac: float = 0.06) -> str:
        r, g, b = (int(hexcolor[i : i + 2], 16) for i in (0, 2, 4))
        return "%02X%02X%02X" % (
            round(r * frac + 255 * (1 - frac)),
            round(g * frac + 255 * (1 - frac)),
            round(b * frac + 255 * (1 - frac)),
        )

    def F(size, color, bold=False):
        return Font(name=T["font"], size=size, color=color, bold=bold)

    C = Alignment(horizontal="center", vertical="center")
    L = Alignment(horizontal="left", vertical="center")
    LT = Alignment(horizontal="left", vertical="top", wrap_text=True)

    # ---------------------------------------------------------- 数据表
    headers = ["月份", "中国利率(%)", "中国CPI同比(%)", "美国联邦基金利率(%)", "美国CPI同比(%)"]
    widths = [11, 21, 21, 21, 21]
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        c = wsD.cell(row=1, column=i, value=h)
        c.font = F(10, T["ink_title"], bold=True)
        c.fill = fill(T["header_fill"])
        c.alignment = L
        c.border = underline
        wsD.column_dimensions[get_column_letter(i)].width = w
    wsD.cell(row=1, column=3).comment = _cpi_note
    wsD.row_dimensions[1].height = 22
    wsD.freeze_panes = "A2"
    note = wsD.cell(row=1, column=7, value="在 A 列最后日期的下一行续填新月份即可，图自动延伸 → 见「说明」表")
    note.font = F(9, T["ink_caption"])
    cols = ["cn_rate", "cn_cpi", "us_ff", "us_cpi"]
    fmts = ["0.00", "0.0#", "0.00", "0.0#"]
    for r, m in enumerate(months, start=2):
        wsD.cell(row=r, column=1, value=m)
        for ci, key in enumerate(cols, start=2):
            v = data[key][r - 2]
            if v is not None:
                wsD.cell(row=r, column=ci, value=v)
    # 整列口径预置数字格式：空值单元格（美国CPI 的 2025-10、2026-10 等）
    # 与未来输入行（缓冲到第 2500 行，约 2207 年）都按列口径显示，新填 3
    # 会显示「3.0」而不是「3」。空单元格仍无值：不影响断线（gap）与公式。
    for r in range(2, 2501):
        a = wsD.cell(row=r, column=1)
        a.number_format = "yyyy-mm"
        a.alignment = C
        for ci in range(2, 6):
            wsD.cell(row=r, column=ci).number_format = fmts[ci - 2]
        for ci in range(1, 6):
            wsD.cell(row=r, column=ci).font = F(10, T["ink_body"])

    # ---------------------------------------------------------- 计算表（隐藏）
    lab = [
        (1, "计算过程（隐藏表，图表联动全靠这里的公式，请勿删除）"),
        (2, "中国利率末行"), (3, "中国CPI末行"), (4, "美国FF末行"), (5, "美国CPI末行"),
        (6, "数据末行(各行最大)"), (7, "最新日期"), (8, "首月"),
        (10, "预设起点"), (11, "生效起点"), (12, "生效终点"),
        (14, "窗口首行 sRow"), (15, "窗口末行 eRow"),
        (17, "中国利率绘图首行"), (18, "中国CPI绘图首行"), (19, "美国FF绘图首行"), (20, "美国CPI绘图首行"),
        (22, "说明: C2:C5 为复选框联动单元格(总览第14行)"),
    ]
    for row, text in lab:
        wsC.cell(row=row, column=1, value=text).font = F(9, T["ink_caption"])
    formulas = {
        2: "=IFERROR(MATCH(9.99E+307,数据!$B:$B),1)",
        3: "=IFERROR(MATCH(9.99E+307,数据!$C:$C),1)",
        4: "=IFERROR(MATCH(9.99E+307,数据!$D:$D),1)",
        5: "=IFERROR(MATCH(9.99E+307,数据!$E:$E),1)",
        6: "=MAX(B2:B5)",
        7: "=INDEX(数据!$A:$A,B6)",
        8: "=INDEX(数据!$A:$A,2)",
        10: (
            '=IF(总览!$C$10="近1年",EDATE(B7,-11),'
            'IF(总览!$C$10="近3年",EDATE(B7,-35),'
            'IF(总览!$C$10="近5年",EDATE(B7,-59),'
            'IF(总览!$C$10="近10年",EDATE(B7,-119),'
            'IF(总览!$C$10="2000年以来",DATE(2000,1,1),'
            'IF(总览!$C$10="全部",B8,B8))))))'
        ),
        11: '=IF(总览!$C$10="自定义",IF(总览!$E$10="",B8,总览!$E$10),B10)',
        12: '=IF(总览!$C$10="自定义",IF(总览!$G$10="",B7,总览!$G$10),B7)',
        14: "=MAX(2,MIN(IF(B11<=B8,2,MATCH(B11,数据!$A:$A,1)),B6))",
        15: "=MAX(B14,MIN(IFERROR(MATCH(B12,数据!$A:$A,1),2),B6))",
        17: "=IF(C2,B14,B15)",
        18: "=IF(C3,B14,B15)",
        19: "=IF(C4,B14,B15)",
        20: "=IF(C5,B14,B15)",
    }
    for row, fml in formulas.items():
        wsC.cell(row=row, column=2, value=fml).font = F(10, T["ink_body"])
    for r in (2, 3, 4, 5, 6, 7, 8, 10, 11, 12, 14, 15, 17, 18, 19, 20):
        wsC.cell(row=r, column=2).number_format = "General"
    for i in range(4):
        wsC.cell(row=2 + i, column=3, value=True)
        wsC.cell(row=2 + i, column=4, value=T["series"][i][0]).font = F(9, T["ink_caption"])
    wsC.cell(row=7, column=2).number_format = "yyyy-mm-dd"
    wsC.cell(row=8, column=2).number_format = "yyyy-mm-dd"
    wsC.cell(row=11, column=2).number_format = "yyyy-mm-dd"
    wsC.cell(row=12, column=2).number_format = "yyyy-mm-dd"
    wsC.sheet_state = "hidden"
    wsC.column_dimensions["A"].width = 30

    # ---------------------------------------------------------- 总览表
    wsV.sheet_view.showGridLines = False
    wsV.sheet_properties.tabColor = T["series"][0][2]
    colspec = {"A": 2.5, "B": 15, "C": 13, "D": 15, "E": 13, "F": 15, "G": 13, "H": 15, "I": 17, "J": 2.5}
    for col, w in colspec.items():
        wsV.column_dimensions[col].width = w
    heights = {1: 30, 2: 18, 4: 20, 5: 18, 6: 26, 7: 16, 9: 20, 10: 22, 11: 14, 13: 20, 14: 20}
    for r, h in heights.items():
        wsV.row_dimensions[r].height = h

    # 标题与副标题
    wsV.merge_cells("B1:I1")
    t = wsV["B1"]
    t.value = "中美利率与 CPI 四曲线"
    t.font = F(18, T["ink_title"], bold=True)
    t.alignment = L
    wsV.merge_cells("B2:I2")
    s = wsV["B2"]
    s.value = '="月度 · "&TEXT(计算!$B$8,"yyyy-mm")&" 至 "&TEXT(计算!$B$7,"yyyy-mm")&" · 追加数据后曲线自动延伸"'
    s.font = F(10, T["ink_caption"])
    s.alignment = L

    # 最新读数（四块，公式驱动）
    wsV["B4"].value = "最新读数"
    wsV["B4"].font = F(11, T["ink_body"], bold=True)
    wsV["C4"].value = "（在数据表末尾填入新行后自动更新）"
    wsV["C4"].font = F(9, T["ink_caption"])
    read_defs = [
        ("B", "C", 2, 0, "0.00"),
        ("D", "E", 3, 1, "0.0#"),
        ("F", "G", 4, 2, "0.00"),
        ("H", "I", 5, 3, "0.0#"),
    ]
    for c1, c2, calc_row, _si, fmt in read_defs:
        color = T["series"][_si][2]
        wsV.merge_cells(f"{c1}5:{c2}5")
        wsV[f"{c1}5"].value = T["series"][_si][0]
        wsV[f"{c1}5"].font = F(10, color, bold=True)
        wsV[f"{c1}5"].alignment = L
        wsV.merge_cells(f"{c1}6:{c2}6")
        v = wsV[f"{c1}6"]
        v.value = f"=INDEX(数据!${chr(ord('B') + _si)}:${chr(ord('B') + _si)},计算!$B${calc_row})"
        v.font = F(15, color, bold=True)
        v.number_format = fmt
        v.alignment = C
        wsV.merge_cells(f"{c1}7:{c2}7")
        mcell = wsV[f"{c1}7"]
        mcell.value = f'="最新 "&TEXT(INDEX(数据!$A:$A,计算!$B${calc_row}),"yyyy-mm")'
        mcell.font = F(9, T["ink_caption"])
        mcell.alignment = L
        for rr in (5, 6, 7):
            for cc in (c1, c2):
                wsV[f"{cc}{rr}"].fill = fill(tint(color))
                wsV[f"{cc}{rr}"].border = box

    # 区间视图控件
    wsV["B9"].value = "区间视图"
    wsV["B9"].font = F(11, T["ink_body"], bold=True)
    ctl = [
        ("B10", "预设", L), ("D10", "自定义起", L), ("F10", "自定义止", L), ("H10", "当前窗口", L),
    ]
    for ref, text, align in ctl:
        wsV[ref].value = text
        wsV[ref].font = F(10, T["ink_body"])
        wsV[ref].alignment = align
    dd = wsV["C10"]
    dd.value = "全部"
    dd.font = F(11, T["ink_title"], bold=True)
    dd.alignment = C
    dd.border = box
    dv = DataValidation(
        type="list",
        formula1='"近1年,近3年,近5年,近10年,2000年以来,全部,自定义"',
        allow_blank=False,
        showErrorMessage=True,
        errorTitle="请从下拉列表选择",
        error="可选项：近1年 / 近3年 / 近5年 / 近10年 / 2000年以来 / 全部 / 自定义",
    )
    wsV.add_data_validation(dv)
    dv.add(dd)
    for ref in ("E10", "G10"):
        c = wsV[ref]
        c.number_format = "yyyy-mm-dd"
        c.font = F(11, T["ink_body"])
        c.alignment = C
        c.border = box
    win = wsV["I10"]
    # 文本须完整落在 I 列内（列宽 17 字符），屏幕与打印渲染都不会被打印区右界截断
    win.value = '=TEXT(计算!$B$11,"yyyy-mm")&" ~ "&TEXT(计算!$B$12,"yyyy-mm")'
    win.font = F(10, T["ink_body"])
    win.alignment = L
    wsV.merge_cells("B11:I11")
    hint = wsV["B11"]
    hint.value = "选预设即刻切换；选「自定义」后，右侧两个日期格生效（填当月任意一天均可，按月对齐）。"
    hint.font = F(9, T["ink_caption"])
    hint.alignment = L

    # 曲线显隐（第 14 行由 COM 阶段放复选框；表单控件标题为 Excel 默认
    # 黑色 9pt——本机 Excel 16 的旧式 Font 对象经 COM 不可用，实测
    # cb.Font.Name/Size/Color 全部抛错，不强行改 VML 以免伤文件完整性）
    wsV["B13"].value = "曲线显隐"
    wsV["B13"].font = F(11, T["ink_body"], bold=True)

    # 脚注（第 42-43 行：图表对象底部约落在 41 行，留足间隙，
    # 避免打印渲染时浮动图表边缘与单元格文字叠印——实测 0.7pt 间隙时
    # 首行脚注被渲染成上下双叠、字形残缺）
    wsV.merge_cells("B42:I42")
    f1 = wsV["B42"]
    f1.value = "悬停曲线可查看数值提示 · 空白月份为官方未发布或数据文件未收录，曲线断开属真实状态 · 加新数据见「说明」表"
    f1.font = F(9, T["ink_caption"])
    f1.alignment = L
    wsV.row_dimensions[42].height = 14
    wsV.merge_cells("B43:I43")
    f2 = wsV["B43"]
    f2.value = "数据来源：人民银行/中国货币网(LPR) · 国家统计局/IMF·IFS(中国CPI) · 美联储 H.15/FRED (FEDFUNDS) · BLS (CPIAUCSL)"
    f2.font = F(9, T["ink_caption"])
    f2.alignment = L
    wsV.row_dimensions[43].height = 14

    # 打印区/页边距：覆盖全部可见内容并水平居中（整页导出用）。
    # 注意 openpyxl 的 fitToWidth 必须同时置 pageSetUpPr.fitToPage=True，
    # 否则 Excel 打印时按 100% 缩放，右侧内容（第 4 读数卡、I10 窗口行）
    # 会被页宽裁掉——实测教训。
    wsV.print_area = "A1:I44"
    wsV.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    wsV.page_setup.orientation = "landscape"  # 内容近方形：横版缩放 0.8 可占满整页（竖版仅 62%）
    wsV.page_setup.fitToWidth = 1
    wsV.page_setup.fitToHeight = 1
    wsV.page_margins.left = 0.4
    wsV.page_margins.right = 0.4
    wsV.page_margins.top = 0.4
    wsV.page_margins.bottom = 0.4
    wsV.print_options.horizontalCentered = True

    # ---------------------------------------------------------- 说明表
    wsS.sheet_view.showGridLines = False
    wsS.sheet_properties.tabColor = "94A3B8"
    wsS.column_dimensions["A"].width = 2.5
    wsS.column_dimensions["B"].width = 96

    def miss_desc(key: str, label: str) -> str:
        miss = [m for m, v in zip(months, data[key]) if v is None]
        if not miss:
            return f"{label}无缺值"
        n = len(miss)
        if all(m.month == 1 for m in miss) and n > 1:
            return f"{label}缺 {n} 个（{miss[0].year}–{miss[-1].year} 各年 1 月，当前数据文件未收录）"
        ex = "、".join(m.isoformat()[:7] for m in miss[:3])
        return f"{label}缺 {n} 个（如 {ex}{'…' if n > 3 else ''}）"

    missing_note = (
        miss_desc("cn_rate", "中国利率")
        + "；" + miss_desc("cn_cpi", "中国CPI")
        + "；" + miss_desc("us_ff", "美国联邦基金利率")
        + "；" + miss_desc("us_cpi", "美国CPI")
        + "。缺值月份曲线断开，不做插值或估算。"
    )

    content: list[tuple[str, str, int]] = [
        ("h", "中美利率与 CPI 四曲线 · 使用说明", 0),
        ("p", "本工作簿无宏、无外部链接，纯 .xlsx。四条曲线的联动（区间、显隐、自动延伸）全部由公式与定义名称驱动。", 0),
        ("h", "一、口径（摘自 docs/REQUIREMENTS.md A2–A5、A8）", 0),
        ("b", "中国利率：中国人民银行一年期贷款基准利率；2019-08-20 起接续 1 年期 LPR（贷款市场报价利率）。按月取「当月最后一个自然日时生效的值」。", 0),
        ("b", "美国联邦基金利率：有效联邦基金利率的月度均值（%）。纽约联储计算、美联储理事会 H.15 发布，FRED 代码 FEDFUNDS。", 0),
        ("b", "CPI：均为月度同比涨幅（%）。美国由 CPIAUCSL（CPI-U 全项目季调指数，1982-84=100）计算 12 个月同比。中国取国家统计局月度库「上年同月=100」口径（同比涨幅＝指数−100）：1998-01 起为国家统计局月度库值；1990-01 至 1997-12 为 IMF（IFS 血统）月度同比——统计局线上月度库该段无值，属推算值，与 1998 年起的官方值不同源（数据表 C1 批注与本表下方来源均已分段标注）。", 0),
        ("b", "利率按月取「当月最后一个自然日生效的值」；数据表一行一个月，1990-01 起。文件里没有的月份才留空——" + missing_note, 0),
        ("h", "二、来源（机构与 URL，详见 docs/DATA_SOURCES_CN.md / DATA_SOURCES_US.md）", 0),
        ("b", "中国人民银行 www.pbc.gov.cn —— 一年期贷款基准利率（1990–2019，含金融年鉴转录核对）", 0),
        ("b", "全国银行间同业拆借中心（中国货币网）www.chinamoney.com.cn —— 1 年期 LPR（2019-08-20 起）", 0),
        ("b", "国家统计局 data.stats.gov.cn（「国家数据」月度库）—— 中国 CPI（1998-01 起）", 0),
        ("b", "IMF data.imf.org（IMF.STA:CPI，IFS 血统）—— 中国 CPI 1990-01 至 1997-12 推算段", 0),
        ("b", "美联储理事会 H.15 / 纽约联储，经 FRED 分发 fred.stlouisfed.org/series/FEDFUNDS —— 有效联邦基金利率月均", 0),
        ("b", "美国劳工统计局 BLS，经 FRED 分发 fred.stlouisfed.org/series/CPIAUCSL —— CPI-U 全项目季调指数（同比由指数计算）", 0),
        ("b", "原始下载与逐点核对记录：data/raw/_download/ 与 docs/DATA_SOURCES_*.md（中国取数 2026-12-01，美国取数 2026-12-01）。", 0),
        ("h", "三、怎么加新数据（三步，加完即自动生效）", 0),
        ("n", "1. 打开「数据」表（表头已冻结），滚动到底部，找到 A 列最后一个日期所在的行。", 0),
        ("n", "2. 在它的下一行 A 列填下一个整月的 1 日：例如最后一行是 2026-10-01，就填 2026-11-01（输入 2026-11-1 也可以，Excel 会识别为日期）。", 0),
        ("n", "3. 在同一行 B–E 列填入该月四个数值；没有的留空（该月官方未发布或文件未收录时，曲线会断开，属正常）。", 0),
        ("b", "填完后回到「总览」：四条曲线与「最新读数」立即更新——不需要任何操作、没有宏、没有外部链接。填错了，直接清除该行内容即可恢复。", 0),
        ("h", "四、工作簿机制（了解即可，不需要操作）", 0),
        ("b", "图表数据源是 5 个定义名称（chtX / chtCNRate / chtCNCPI / chtUSFF / chtUSCPI），指向由隐藏表「计算」算出的动态区间；区间终点取每列最后一个数值所在行，因此在末尾追加行，曲线自动延伸。", 0),
        ("b", "区间视图：总览 C10 选预设；选「自定义」后 E10 / G10 的起止日期生效。图表横轴为日期轴，刻度标签水平排布、间隔随窗口跨度自动疏密（全跨度约 3 年一格、近 10/5/3 年约 10/5/3 个月一格、近 1 年逐月），窗口变化时坐标轴自动跟随。", 0),
        ("b", "曲线显隐：总览第 14 行的四个复选框，分别控制四条曲线，点一下立即生效。", 0),
        ("b", "空白单元格按「留空（断线）」处理（DisplayBlanksAs=gap），不会画成 0，也不会把未来空行画出来。", 0),
        ("h", "五、重建与自测", 0),
        ("b", "重建：uv run --with openpyxl --with pywin32 python scripts/build_workbook.py（可用 --data-dir、--out 指定别的目录；重建时 Excel 窗口会短暂弹出，属预期）。", 0),
        ("b", "自测：uv run --with openpyxl --with pywin32 --with pillow python tests/run_all.py。", 0),
        ("p", f"工作簿作者：{AUTHOR}", 0),
    ]
    row = 1
    for kind, text, _x in content:
        cell = wsS.cell(row=row, column=2, value=text)
        cell.alignment = LT
        if kind == "h":
            cell.font = F(12, T["ink_title"], bold=True)
            wsS.row_dimensions[row].height = 26
            row += 2  # 标题后留一空行
        else:
            cell.font = F(10.5, T["ink_body"] if kind != "p" else T["ink_caption"])
            lines = max(1, -(-len(text) // 46))
            wsS.row_dimensions[row].height = 17 * lines + 6
            row += 2 if kind == "b" else 1
    wb.save(out_path)


# ---------------------------------------------------------------- COM 阶段
def build_com_phase(out_path: str) -> None:
    import win32com.client as win32

    T = THEME
    XL_LINE = 4              # xlLine 无标记折线
    XL_NOT_PLOTTED = 1       # 空白=留空断线（实测 1=断线 2=按0 3=连线）
    XL_TIMESCALE = 3         # 日期轴
    XL_TICK_LABEL_HORIZONTAL = -4128  # 刻度标签水平排布（避免自动竖排错行）
    XL_LEGEND_BOTTOM = -4107
    MSO_SOLID, MSO_DASH = 1, 4

    def rgb(hexcolor: str) -> int:
        r, g, b = (int(hexcolor[i : i + 2], 16) for i in (0, 2, 4))
        return (b << 16) | (g << 8) | r

    xl = win32.DispatchEx("Excel.Application")
    # 实测：Excel 不可见时建图，日期轴刻度标签的布局计算会得不出结果（标签
    # 被整体丢弃）；可见时正常。重建时会短暂弹出 Excel 窗口，属预期行为。
    xl.Visible = True
    xl.DisplayAlerts = False
    try:
        # 先让 Excel 归一化一次 openpyxl 写出的文件（计算并落盘缓存值），
        # 再重新打开建图——实测：在未经 Excel 保存过的文件里直接建图，
        # 日期轴标签的自动布局会算不出标签空间（挤压成细条）；
        # 先 Save+重开后再建图则布局正常（scratch A/B 实测）。
        wb = xl.Workbooks.Open(os.path.abspath(out_path))
        xl.Calculate()
        wb.Save()
        wb.Close(False)

        wb = xl.Workbooks.Open(os.path.abspath(out_path))
        xl.Calculate()
        wsD = wb.Worksheets("数据")
        wsV = wb.Worksheets("总览")

        # ---- 定义名称（sheet 级，挂在 数据 上）
        names = {
            "chtX": "=INDEX(数据!$A:$A,计算!$B$14):INDEX(数据!$A:$A,计算!$B$15)",
            "chtCNRate": "=INDEX(数据!$B:$B,计算!$B$17):INDEX(数据!$B:$B,计算!$B$15)",
            "chtCNCPI": "=INDEX(数据!$C:$C,计算!$B$18):INDEX(数据!$C:$C,计算!$B$15)",
            "chtUSFF": "=INDEX(数据!$D:$D,计算!$B$19):INDEX(数据!$D:$D,计算!$B$15)",
            "chtUSCPI": "=INDEX(数据!$E:$E,计算!$B$20):INDEX(数据!$E:$E,计算!$B$15)",
        }
        for nm, ref in names.items():
            wsD.Names.Add(Name=nm, RefersTo=ref)

        # ---- 复选框（总览第 14 行，联动 计算!C2:C5）
        # 标题字体保持 Excel 默认（黑色 9pt）：本机 Excel 16 的表单控件
        # 旧式 Font 对象经 COM 不可用（cb.Font.* 全部抛错，实测 scratch
        # /cbfont.py），不用 VML 手术换字体，以免伤及文件完整性。
        for i, (disp, _nm, _color, _dash) in enumerate(T["series"]):
            col = ["B", "D", "F", "H"][i]
            left = wsV.Range(f"{col}14").Left + 1
            top = wsV.Range("B14").Top + 1
            width = wsV.Range(f"{col}14:{chr(ord(col) + 1)}14").Width - 4
            cb = wsV.CheckBoxes().Add(left, top, width, 18)
            cb.Caption = disp
            cb.LinkedCell = f"计算!$C${2 + i}"
            cb.Value = 1

        # ---- 图表
        left = wsV.Range("B16").Left
        top = wsV.Range("B16").Top
        width = wsV.Range("B16:I16").Width
        co = wsV.ChartObjects().Add(left, top, width, T["chart_h_pt"])
        co.Name = "总览图"
        ch = co.Chart
        ch.ChartType = XL_LINE
        ch.DisplayBlanksAs = XL_NOT_PLOTTED
        ch.HasTitle = False

        for i, (disp, nm, color, dashed) in enumerate(T["series"]):
            s = ch.SeriesCollection().NewSeries()
            s.Formula = f'=SERIES("{disp}",数据!chtX,数据!{nm},{i + 1})'
            ln = s.Format.Line
            ln.ForeColor.RGB = rgb(color)
            ln.Weight = T["line_weight"]
            ln.DashStyle = MSO_DASH if dashed else MSO_SOLID
            s.Smooth = False

        # 图表区（不动 PlotArea.Format，避免布局冻结）
        ch.ChartArea.Format.Line.Visible = False
        ch.ChartArea.Format.Fill.Solid()
        ch.ChartArea.Format.Fill.ForeColor.RGB = rgb("FFFFFF")
        ch.ChartArea.Font.Name = T["font"]
        ch.ChartArea.Font.Size = 9
        ch.ChartArea.Font.Color = rgb(T["axis_text"])

        # 图例
        ch.HasLegend = True
        ch.Legend.Position = XL_LEGEND_BOTTOM
        ch.Legend.Font.Size = 9
        ch.Legend.Font.Name = T["font"]

        # X 轴：日期轴（xlTimeScale），刻度单位/标签间距全部自动（Excel 按窗口
        # 跨度自选：全跨度约每 37 个月一个标签，近 10/5/3 年约每 10/5/3 个月，
        # 近 1 年逐月——实测 scratch/ax_props.py）。标签方向强制水平
        # （xlTickLabelOrientationHorizontal）：默认的 Automatic 在标签放不下时
        # 会竖排+错行，实测产生 1 年/2 年交替的不均匀间隔（用户复核指出的
        # 问题）；水平方向让 Excel 改走「均匀自动跳排」，间隔规整。仍是无宏、
        # 名称驱动窗口、追加行自动延伸。
        ax = ch.Axes(1)
        ax.CategoryType = XL_TIMESCALE
        ax.TickLabels.NumberFormat = T["x_label_fmt"]
        ax.TickLabels.NumberFormatLinked = False
        ax.TickLabels.Orientation = XL_TICK_LABEL_HORIZONTAL
        ax.TickLabels.Font.Size = 9
        ax.TickLabels.Font.Name = T["font"]
        ax.TickLabels.Font.Color = rgb(T["axis_text"])
        ax.HasMajorGridlines = False
        ax.Format.Line.ForeColor.RGB = rgb(T["axis_line"])
        ax.MajorTickMark = 3  # xlOutside

        # Y 轴
        ay = ch.Axes(2)
        ay.TickLabels.NumberFormat = "0.0"
        ay.TickLabels.NumberFormatLinked = False
        ay.TickLabels.Font.Size = 9
        ay.TickLabels.Font.Name = T["font"]
        ay.TickLabels.Font.Color = rgb(T["axis_text"])
        ay.HasMajorGridlines = True
        gl = ay.MajorGridlines.Format.Line
        gl.ForeColor.RGB = rgb(T["grid"])
        gl.Weight = 0.75
        ay.Format.Line.Visible = False
        ay.HasTitle = True
        ay.AxisTitle.Text = "同比 / 利率（%）"
        ay.AxisTitle.Font.Size = 9
        ay.AxisTitle.Font.Name = T["font"]
        ay.AxisTitle.Font.Color = rgb(T["axis_text"])

        xl.Calculate()
        # 保存前重置视口：构建会话的激活/导出会把滚动位置写进
        # sheetView/topLeftCell，用户重建出来的文件一打开就从第 N 行
        # 开始（审查实测出现过 topLeftCell="A12"）。逐表归位到 A1、
        # 滚动归零，最后停在「总览」。Goto/Select 在图表深度格式化后
        # 的会话里可能抛「方法无效」，逐级降级并记录实际生效的路径。
        for _ws in (wsV, wsD, wb.Worksheets("说明"), wb.Worksheets("计算")):
            _ws.Activate()
            done = False
            try:
                xl.Goto(_ws.Range("A1"), True)
                done = True
            except Exception:
                pass
            if not done:
                try:
                    _ws.Range("A1").Select()
                    done = True
                except Exception:
                    pass
            try:
                _aw = xl.ActiveWindow
                if _aw is not None:
                    _aw.ScrollRow = 1
                    _aw.ScrollColumn = 1
            except Exception:
                pass
        wsV.Activate()
        try:
            xl.Goto(wsV.Range("A1"), True)
        except Exception:
            try:
                wsV.Range("A1").Select()
            except Exception:
                pass
        wb.Save()
        wb.Close(False)
    finally:
        try:
            xl.Quit()
        except Exception:
            pass


# ---------------------------------------------------------------- 入口
def main() -> None:
    here = os.path.dirname(os.path.abspath(__file__))
    repo = os.path.dirname(here)
    ap = argparse.ArgumentParser(description="重建《中美利率与CPI四曲线.xlsx》")
    ap.add_argument("--data-dir", default=os.path.join(repo, "data", "raw"))
    ap.add_argument("--out", default=os.path.join(repo, "中美利率与CPI四曲线.xlsx"))
    args = ap.parse_args()

    out_abs = os.path.abspath(args.out)
    data = load_all(args.data_dir)

    if os.path.exists(out_abs):
        os.remove(out_abs)
    build_python_phase(out_abs, data)
    build_com_phase(out_abs)

    with open(out_abs, "rb") as f:
        digest = hashlib.sha256(f.read()).hexdigest()
    months = data["months"]
    stats = {
        "out": out_abs,
        "sha256": digest,
        "rows": len(months),
        "first_month": months[0].isoformat(),
        "last_month": months[-1].isoformat(),
        "nonblank": {
            "cn_rate": sum(1 for v in data["cn_rate"] if v is not None),
            "cn_cpi": sum(1 for v in data["cn_cpi"] if v is not None),
            "us_ff": sum(1 for v in data["us_ff"] if v is not None),
            "us_cpi": sum(1 for v in data["us_cpi"] if v is not None),
        },
    }
    print(json.dumps(stats, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
