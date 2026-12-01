#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
verify_com.py — V3/V4/V5/V6 交互自检（真实 Excel，COM）。

用法:
    uv run --with pywin32 --with pillow python tests/verify_com.py [工作簿路径] [--scratch 目录]

V3 自动更新：在副本的数据表末尾追加一行（9.99/8.88/7.77/6.66，2026-11），
             前后读各序列非空点数/末点日期与「最新读数」。
V4 联动：改 C10 预设与自定义起止日期 → 读坐标轴 MinimumScale/MaximumScale；
         切 计算!C2 → 读系列 Values 点数。
V5 渲染：导出总览图 PNG（全部/近1年），PIL 统计四色线像素；读图表设计属性
         与 Excel 提示设置。
V6 打开无损：原文件哈希在验证前后不变（所有操作只发生在副本上）。

作者: 王洪峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import shutil
import sys
from typing import Any

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
DEFAULT_WB = os.path.join(PROJ, "中美利率与CPI四曲线.xlsx")

# 与 docs/DESIGN.md 一致的期望值
EXPECT = {
    "colors": ["C2410C", "B7791F", "1D4ED8", "0369A1"],
    "dash": [1, 4, 1, 4],  # 1=实线 4=虚线（利率实线、CPI 虚线）
    "weight": 2.25,
    "font": "微软雅黑",
    "legend_pos": -4107,
    "blanks": 1,
}

XL_UP = -4162


def com_rgb_to_hex(v: int) -> str:
    return format(((v & 0xFF) << 16) | (v & 0xFF00) | ((v >> 16) & 0xFF), "06X")


def sha256_of(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def ser_state(ch) -> dict:
    out = {}
    for s in ch.SeriesCollection():
        vals = list(s.Values)
        xs = list(s.XValues)
        nonblank = sum(1 for v in vals if v is not None)
        out[str(s.Name)] = {
            "n": len(vals),
            "nonblank": nonblank,
            "last_x": str(xs[-1])[:10] if xs else None,
        }
    return out


def readings(wsV) -> dict:
    out = {}
    for col, key in ((2, "cn_rate"), (4, "cn_cpi"), (6, "us_ff"), (8, "us_cpi")):
        v = wsV.Cells(6, col).Value
        m = wsV.Cells(7, col).Value
        out[key] = {"value": round(float(v), 4) if v is not None else None,
                    "month": str(m).replace("最新 ", "") if m else None}
    return out


def axis_state(ch) -> dict:
    ax = ch.Axes(1)
    return {"min": str(dt.datetime(1899, 12, 30) + dt.timedelta(days=float(ax.MinimumScale)))[:10],
            "max": str(dt.datetime(1899, 12, 30) + dt.timedelta(days=float(ax.MaximumScale)))[:10]}


def main() -> int:
    args = sys.argv[1:]
    wb_path = os.path.abspath(DEFAULT_WB)
    scratch = os.path.join(os.environ.get("TMPDIR", "."), "wbcheck")
    i = 0
    while i < len(args):
        if args[i] == "--scratch":
            scratch = args[i + 1]
            i += 2
        else:
            wb_path = os.path.abspath(args[i])
            i += 1
    os.makedirs(scratch, exist_ok=True)

    rep: dict[str, Any] = {"workbook": wb_path}
    ok = True

    # ---------------- V6（前）: 原文件哈希
    hash_before = sha256_of(wb_path)
    copy_path = os.path.join(scratch, "verify_copy.xlsx")
    shutil.copy(wb_path, copy_path)
    rep["sha256_original_before"] = hash_before

    import win32com.client as win32

    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = True  # Export 需要可见窗口才能拿到当前渲染（实测）
    xl.DisplayAlerts = False
    try:
        # ---------------- V6（打开）: 默认方式打开副本，无修复报错
        wb = xl.Workbooks.Open(copy_path)
        rep["open_ok"] = True
        rep["open_sheets"] = [ws.Name for ws in wb.Worksheets]
        rep["calc_mode"] = xl.Calculation  # -4105 = xlCalculationAutomatic
        wsV = wb.Worksheets("总览")
        wsD = wb.Worksheets("数据")
        wsC = wb.Worksheets("计算")
        ch = wsV.ChartObjects("总览图").Chart

        # ---------------- V3（前）
        last_row = wsD.Cells(wsD.Rows.Count, 1).End(XL_UP).Row
        last_month = wsD.Cells(last_row, 1).Value
        last_month = last_month.date() if hasattr(last_month, "date") else dt.date(1899, 12, 30) + dt.timedelta(days=float(last_month))
        nxt = dt.date(last_month.year + (last_month.month // 12), last_month.month % 12 + 1, 1)
        rep["before"] = {"last_row": last_row, "last_month": last_month.isoformat()[:10],
                         "series": ser_state(ch), "readings": readings(wsV)}

        # ---------------- V3（追加一行：9.99 / 8.88 / 7.77 / 6.66，2026-11）
        r = last_row + 1
        serial = (nxt - dt.date(1899, 12, 30)).days
        wsD.Cells(r, 1).Value2 = serial
        wsD.Cells(r, 1).NumberFormat = "yyyy-mm"
        for c, (v, fmt) in enumerate([(9.99, "0.00"), (8.88, "0.0#"), (7.77, "0.00"), (6.66, "0.0#")], start=2):
            wsD.Cells(r, c).Value = v
            wsD.Cells(r, c).NumberFormat = fmt
        # 不做任何手工 Calculate——依赖 Excel 自动重算（R3）
        rep["after_nocalc"] = {"series": ser_state(ch), "readings": readings(wsV)}
        xl.Calculate()
        rep["after_calc"] = {"series": ser_state(ch), "readings": readings(wsV)}
        rep["v3_series_extended"] = all(
            rep["after_calc"]["series"][k]["n"] == rep["before"]["series"][k]["n"] + 1
            for k in rep["before"]["series"])
        ok = ok and rep["v3_series_extended"]
        rep["v3_readings_moved"] = (
            rep["after_calc"]["readings"]["cn_rate"]["value"] == 9.99
            and rep["after_calc"]["readings"]["cn_rate"]["month"] == nxt.isoformat()[:7])
        ok = ok and rep["v3_readings_moved"]

        # ---------------- V3（清理追加行，恢复）
        wsD.Range(wsD.Cells(r, 1), wsD.Cells(r, 5)).Clear()
        xl.Calculate()
        rep["after_revert"] = {"series": ser_state(ch)}
        rep["v3_revert_ok"] = all(
            rep["after_revert"]["series"][k]["n"] == rep["before"]["series"][k]["n"]
            for k in rep["before"]["series"])
        ok = ok and rep["v3_revert_ok"]

        # ---------------- V4（区间）
        rep["v4_axis"] = {}
        wsV.Range("C10").Value = "近10年"
        xl.Calculate()
        ax_10y = axis_state(ch)
        rep["v4_axis"]["近10年"] = ax_10y
        wsV.Range("C10").Value = "自定义"
        # COM 写入不像手输那样自动把文本转成日期，必须写真日期序列
        wsV.Range("E10").Value2 = (dt.date(2008, 1, 5) - dt.date(1899, 12, 30)).days
        wsV.Range("G10").Value2 = (dt.date(2012, 6, 15) - dt.date(1899, 12, 30)).days
        xl.Calculate()
        ax_custom = axis_state(ch)
        rep["v4_axis"]["自定义2008-01~2012-06"] = ax_custom
        wsV.Range("E10").Clear()
        wsV.Range("G10").Clear()
        wsV.Range("C10").Value = "全部"
        xl.Calculate()
        rep["v4_axis"]["全部"] = axis_state(ch)
        a10 = rep["v4_axis"]["近10年"]
        ac = rep["v4_axis"]["自定义2008-01~2012-06"]
        af = rep["v4_axis"]["全部"]

        def month_index(s: str) -> int:
            return int(s[:4]) * 12 + int(s[5:7])

        # 日期轴 crossBetween=between 有半个槽位扩展：轴界可在请求窗口外 ±1 个月
        rep["v4_axis_follows"] = (
            abs(month_index(a10["min"]) - (2016 * 12 + 11)) <= 1
            and a10["max"][:7] == "2026-10"
            and abs(month_index(ac["min"]) - (2008 * 12 + 1)) <= 1
            and ac["max"][:7] == "2012-06"
            and af["min"][:7] == "1990-01"
            and af["max"][:7] == "2026-10")
        ok = ok and rep["v4_axis_follows"]

        # ---------------- V4（显隐）
        s1 = ch.SeriesCollection(1)
        n_on = len(list(s1.Values))
        wsC.Range("C2").Value = False
        xl.Calculate()
        n_off = len(list(s1.Values))
        cb = wsV.CheckBoxes(1)
        cb_state = cb.Value
        wsC.Range("C2").Value = True
        xl.Calculate()
        n_back = len(list(s1.Values))
        rep["v4_toggle"] = {"on_points": n_on, "off_points": n_off, "restored_points": n_back,
                            "checkbox_linked_value_when_off": cb_state}
        rep["v4_toggle_ok"] = (n_on > 400 and n_off <= 2 and n_back == n_on)
        ok = ok and rep["v4_toggle_ok"]

        # ---------------- V5（渲染）
        png_full = os.path.join(scratch, "render_full.png")
        png_1y = os.path.join(scratch, "render_1y.png")
        xl.ActiveWindow.Zoom = 100
        wsV.Activate()
        ch.Export(png_full, "PNG")
        wsV.Range("C10").Value = "近1年"
        xl.Calculate()
        wsV.Activate()
        ch.Export(png_1y, "PNG")
        wsV.Range("C10").Value = "全部"
        xl.Calculate()
        rep["v5_png"] = [png_full, png_1y]

        # 设计属性读回（与 DESIGN.md 对照）
        design = {"chart_font": [ch.ChartArea.Font.Name, float(ch.ChartArea.Font.Size)],
                  "legend_pos": ch.Legend.Position,
                  "display_blanks": ch.DisplayBlanksAs,
                  "x_axis_type": ch.Axes(1).CategoryType,
                  "series": []}
        for s in ch.SeriesCollection():
            ln = s.Format.Line
            design["series"].append({
                "name": str(s.Name),
                "color": com_rgb_to_hex(ln.ForeColor.RGB),
                "dash": int(ln.DashStyle),
                "weight": float(ln.Weight),
            })
        rep["v5_design"] = design
        for k, (s, want_c, want_d) in enumerate(zip(design["series"], EXPECT["colors"], EXPECT["dash"])):
            ok = ok and s["color"] == want_c and s["dash"] == want_d and abs(s["weight"] - EXPECT["weight"]) < 0.01
        ok = ok and design["legend_pos"] == EXPECT["legend_pos"] and design["display_blanks"] == EXPECT["blanks"]
        ok = ok and design["chart_font"][0] == EXPECT["font"]

        # 悬停提示（Excel 内置）未被关掉
        rep["v5_tooltips"] = {
            "ShowChartTipNames": bool(xl.ShowChartTipNames),
            "ShowChartTipValues": bool(xl.ShowChartTipValues),
        }
        ok = ok and rep["v5_tooltips"]["ShowChartTipValues"]

        # PIL 像素统计（四色线各至少 200 px；图例条内四色齐全）
        from PIL import Image

        pix = {}
        im = Image.open(png_full).convert("RGB")
        w, h = im.size
        px = im.load()
        for hexc in EXPECT["colors"]:
            r0, g0, b0 = (int(hexc[j : j + 2], 16) for j in (0, 2, 4))
            pix[hexc] = sum(
                1 for y in range(0, h, 2) for x in range(0, w, 2)
                if abs(px[x, y][0] - r0) < 28 and abs(px[x, y][1] - g0) < 28 and abs(px[x, y][2] - b0) < 28
            ) * 4
        rep["v5_pixels_full"] = pix
        ok = ok and all(v >= 200 for v in pix.values())
        im1 = Image.open(png_1y).convert("RGB")
        w1, h1 = im1.size
        px1 = im1.load()
        leg = {}
        for hexc in EXPECT["colors"]:
            r0, g0, b0 = (int(hexc[j : j + 2], 16) for j in (0, 2, 4))
            leg[hexc] = sum(
                1 for y in range(int(h1 * 0.9), h1) for x in range(0, w1, 2)
                if abs(px1[x, y][0] - r0) < 30 and abs(px1[x, y][1] - g0) < 30 and abs(px1[x, y][2] - b0) < 30
            )
        rep["v5_legend_pixels_1y"] = leg
        ok = ok and all(v >= 8 for v in leg.values())

        # X 轴刻度标签布局（水平方向 + 自动跳排）：近1年应逐月且间隔规整，
        # 全跨度应有一排可数标签
        import statistics as _st

        def label_stats(png: str) -> dict[str, Any]:
            imx: Any = Image.open(png).convert("RGB")
            w2, h2 = imx.size
            p2: Any = imx.load()
            ay = None
            for y in range(int(h2 * 0.4), h2 - 60):
                n = sum(1 for x in range(60, w2 - 40, 2)
                        if abs(p2[x, y][0] - 203) < 16 and abs(p2[x, y][1] - 213) < 16
                        and abs(p2[x, y][2] - 225) < 16)
                if n >= 150:
                    ay = y
                    break
            if ay is None:
                return {"n": 0}
            # 标签带：轴线之下第一个「密集文本行组」（图例文字也是灰字，
            # 在更下方，用行组间隔区分；数据线贴近 0 线时会压过轴线，故
            # 不能用彩色行从上往下定位图例）
            dense_rows = []
            cap = int(0.6 * ((w2 - 40 - 70) // 2))  # 文字行的墨量上限，超过=整行横线（轴线）
            for y in range(ay + 4, h2 - 30):
                n = sum(1 for x in range(70, w2 - 40, 2)
                        if sum(p2[x, y]) < 700 and max(p2[x, y]) - min(p2[x, y]) < 60
                        and not (abs(p2[x, y][0] - 229) < 12 and abs(p2[x, y][1] - 231) < 12
                                 and abs(p2[x, y][2] - 235) < 12))
                if 20 <= n < cap:
                    dense_rows.append(y)
            if not dense_rows:
                return {"n": 0}
            grp = [dense_rows[0]]
            for y in dense_rows[1:]:
                if y - grp[-1] <= 20:
                    grp.append(y)
                else:
                    break
            y0, y1 = grp[0] - 2, grp[-1] + 2
            cols2 = [x for x in range(70, w2 - 40)
                     if any(sum(p2[x, y]) < 700 and max(p2[x, y]) - min(p2[x, y]) < 60
                            and not (abs(p2[x, y][0] - 229) < 12 and abs(p2[x, y][1] - 231) < 12
                                     and abs(p2[x, y][2] - 235) < 12)  # 排除 E5E7EB 网格线
                            for y in range(y0, y1))]
            cl2: list[int] = []
            for x in cols2:
                if cl2 and x - cl2[-1] <= 16:
                    cl2[-1] = x
                else:
                    cl2.append(x)
            gaps2 = [cl2[i + 1] - cl2[i] for i in range(len(cl2) - 1)]
            med = round(_st.median(gaps2)) if gaps2 else 0
            cv = round(_st.pstdev(gaps2) / _st.mean(gaps2), 3) if len(gaps2) > 3 and _st.mean(gaps2) else None
            return {"n": len(cl2), "gap_med": med, "gap_cv": cv}

        st_1y = label_stats(png_1y)
        st_full = label_stats(png_full)
        rep["v5_axis_labels"] = {"近1年": st_1y, "全部": st_full}
        ok = ok and st_1y["n"] >= 10 and st_1y.get("gap_cv") is not None and st_1y["gap_cv"] < 0.15
        ok = ok and st_full["n"] >= 8 and 45 <= st_full.get("gap_med", 0) <= 80

        # ---------------- 关闭（不保存副本）
        wb.Close(False)
    finally:
        try:
            xl.Quit()
        except Exception:
            pass

    # ---------------- V6（后）: 原文件哈希不变
    hash_after = sha256_of(wb_path)
    rep["sha256_original_after"] = hash_after
    rep["v6_original_untouched"] = hash_after == hash_before
    ok = ok and rep["v6_original_untouched"]

    rep["PASS"] = ok
    print(json.dumps(rep, ensure_ascii=False, indent=1, default=str))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
