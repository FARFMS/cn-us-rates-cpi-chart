#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""exe_selftest.py — E1 exe 自检：dist/观澜.exe 的离线纵切验收
（REQUIREMENTS §6 的 B1/B2/B4/B5/S1/S2/S5/S6/S7 可脚本化部分，
§11 起 E1-16..E1-21 覆盖深证成指内置部分 X1–X4）。

用法（在仓库根目录）:
    uv run --with openpyxl --with pywin32 python tests/exe_selftest.py
    python tests/exe_selftest.py --only index_builtin,index_scale   # 只跑指定步骤（变异子集）
    python tests/exe_selftest.py --skip-mutations                   # 跳过 E1-21（变异全量旁证用）

检查内容:
    E1-1 内置数据 == data/raw 按 scripts/build_workbook.py 规则展开（逐值）
    E1-2 内置数据 == 工作簿「数据」表（openpyxl 只读，不启动 Excel）
    E1-3 补录一行 → 点数+1、读数卡变化、重启仍在；删除后还原
    E1-4 --hidden 隐藏系列 → 其点数 0，其余不变
    E1-5 六个预设的「当前窗口」文字 + 自定义起止（非 1 日按月对齐）
    E1-6 引用程序集只有系统自带项（PowerShell ReflectionOnlyLoadFrom）
    E1-7 带 --data-dir 运行前后：exe 所在目录无新增文件、HKCU 无程序名相关新增
    E1-8 一条命令重建（scripts/build_exe.py --out 临时路径）→ dump-state 一致
    E1-9 5 张截图（scratch/exe/v1/）：PNG 尺寸、四色曲线像素计数、隐藏色≈0、
         UI 矩形几何断言（本会话无法用视觉工具看图，采用几何+像素自检，如实登记）
    E1-10 既有三段自测 tests/run_all.py 重跑 + 工作簿 sha256 前后不变
    E1-11（收尾修订）「自定义起/止」默认值跟随当前生效数据：止=数据最后一个月、
         起=止往前 119 个月（与「近10年」预设同口径）；在内置数据 / 在线快照
         （预置合法落盘文件，不联网）/ 添加数据 / 恢复内置数据 之后都成立；
         补录越过 MaxDate（2099-12）的月份时默认值夹回界内（不抛
         ArgumentOutOfRangeException）；--from/--to 已指定的一侧不被数据刷新重置；
         显式 --from/--to 恰等于默认值时也计为已设定（独审 Minor：值未变化不
         触发 ValueChanged，靠 ApplyOptions 直接置 touched；dump-state 暴露
         custom_from_touched / custom_to_touched 供断言）
    E1-12（改名「观澜」，REQUIREMENTS §7）T1 用户可见名称：dump-state 的 exe 字段、
         文件属性（产品名称/文件说明/原始文件名，PowerShell 读数）、窗口标题、
         界面左上标题、命令行用法头都写「观澜」；T3 默认数据目录名保持
         `中美利率与CPI四曲线` 不变（源码核对）
    E1-13（REQUIREMENTS §8 U6；§11.9 升 1.2.1.0）exe 文件属性：
         FileVersion / ProductVersion == 1.2.1.0（app/AssemblyInfo.cs 三特性同设，
         与程序内「观澜 1.2.1」一致）
    E1-14（REQUIREMENTS §9 V1）exe 图标：PowerShell + System.Drawing 提取
         [Icon]::ExtractAssociatedIcon(exe) 非空且 32×32；与 app/观澜.ico 的
         32 档逐点比对（1024 点全比，容忍度 0）。ico 参照用纯 stdlib 解码
         （解析 ICONDIR→PNG/BMP 帧），不走 GDI+ `Icon(ico,32,32)`——实测后者在
         Pillow 全 PNG 帧 ICO 上选帧/透明语义错乱（与真帧 1024 点全不一致，
         请求 256 返回 128×128），属选帧级差异而非可阈值化的转换差异；
         另断言非全透明（alpha>0 像素数为正且占比合理）。去掉 /win32icon 的
         构建：①通常仍非空（退回 .exe 关联的默认图标）但②必不一致——
         该步变红，即 §9 V4 的变异断言有效。
    E1-15（REQUIREMENTS §10 W2）窗口图标（标题栏/任务栏/Alt+Tab）：dump-state
         的 form_icon.sha16（this.Icon 经 Icon.Save 回写字节的 sha256 前 16 位）
         == sha256(app/观澜.ico)[:16]、bytes == 文件字节数——流构造的 Icon
         回写即原始 ICO 全字节，整文件同一性覆盖全部 10 档（含 32/16 档）。
         不用 Icon.ToBitmap 取像素（.NET 4.8 上全 PNG 帧 ICO 的 ToBitmap 像素
         错乱、HICON 本身正确），真实窗口 HICON 的逐像素证据另见
         scratch/exe/window_icon_report.md。去掉 MainForm 的 Icon 赋值的
         构建：回退 Form.DefaultIcon，指纹必不符——该步变红（§10 W2 变异
         断言有效）。
    E1-16（§11 X1）内置日线 == data/raw/sz_index_399001_daily.csv：rows 8733、
         首末日期 1991-04-03 / 2026-12-04、末日收盘 10701.0591、嵌入资源整文件
         sha256 一致（内置态下 index.csv_sha256 与第 2 轮新增的
         index.builtin_csv_sha256 同值）；--index-date 关键日逐值：1994-07-20
         =1000、2007-10-10=19264.0375、2015-06-12=18098.2743、2021-02-10
         =15962.2497、2026-12-04=10701.0591；非交易日 2026-12-05（周六）回落
         到 2026-12-04；坏日期 → 退出码 2
    E1-17（§11 X3）缩放比例：默认 1/1000；--index-scale 接受 1、1/10000、
         0.0004、1/250；越界夹紧（2→1、0.00001→1/10000）；非法（abc）回退默认；
         图例文字随倍率（深证成指 ×1/1000 / ×1/1）；记住：数据目录 ui_settings.txt
         落盘后下次启动恢复（--index-scale 与 --add 同语义持久化）、显式 CLI 覆盖
         设置文件、坏设置文件回退默认
    E1-18（§11 X4）第五张读数卡（10,701.06 / 最新 2026-12-04，原始点位不缩放）
         与悬停行：--hover 月 → 不晚于该月月末的最近交易日 + 原始点位（期望值由
         data/raw 推导）；早于 1991-04-03 的月份 hover.index 为 null
    E1-19（§11 X2）像素证据 + 性能：真实开窗（--screenshot 离屏显示 + 
         DrawToBitmap，--test-endpoint http://127.0.0.1:1 保持离线）「全部」区间：
         1994-07-20 的 X 位置、Y=1000×k 处 ±6px 邻域内找到第五色（#7C3AED）像素
         且纵向范围覆盖期望 Y；--index-hidden 后同一邻域无第五色像素。分类用
         「白底×系列色」混色射线投影（抗锯齿容差：残差 ≤28、覆盖率 α≥0.30；
         纯色残差 0——最近邻欧氏会把 50% 天蓝混色误判为紫，不可用）。容差依据：
         线宽 1.5pt（96dpi 2px / 125% 2.5px）+ 抽稀桶的纵向扫过 + 像素取整。
         性能：预热后取 3 个稳态 paint_ms 样本（最近一次完整 OnPaint 实测）的
         中位数 ≤ 100ms
    E1-20（占位说明：X2 的几何半边由 dump 的 index.queried.x_pixel/y_pixel 与
         截图共用同一套换算保证——EnsurePlotRect/EnsureYRange/XOf/YOf 与绘制同源）
    E1-21（§11 变异）逐个注入缺陷→重建→跑 E1-16..E1-19 子集→还原→重建：
         ① 注释掉指数画线调用 → E1-19 变红（像素消失），其余仍绿；
         ② ScaleUtil.Clamp 去掉夹紧 → E1-17 变红（越界值原样进入 dump），其余仍绿；
         ③ 默认倍率改 1/100 → E1-17 变红（默认值断言），其余仍绿。还原后全绿。
         ④（M2，§11.7）RowIndexOfDate 的 (d-1) 改成 d → E1-22 变红（独立公式
            断言发现横坐标系统性偏移；上批的像素盒子与绘制同源自检不出）；
         ⑤（M2，§11.7）抽稀改成每列只留第一个点 → E1-23 变红（纵向包络塌缩）。
         还原后全绿。
    E1-22（M2-a，§11.7 独审遗留）横坐标独立公式断言：期望 x 由测试里的独立公式
         从 data 文件（builtin.csv 月份行 + sz 基准交易日）算出，不取自 dump 的
         换算结果；多区间（全部/近1年/近5年/自定义宽窗/窄窗/早段窗）× 多关键日
         （月初/月中/月末/序列首末日/窗口外日期），容差 0.5px
    E1-23（M2-b，§11.7 独审遗留）抽稀后的纵向包络断言：同一像素列的纵向跨度
         不因抽稀变小——逐列比期望跨度（独立复算 yMin/yMax，含 M1 的对齐前
         步长语义）与截图中实际第五色像素的跨度，容差 5px
    E1-24（§11.9 用户实测反馈，2026-12-07）缩放比例下拉框走**真实界面控件
         路径**：启动真实窗口（--data-dir 临时目录 + --test-endpoint 127.0.0.1:1
         保持离线），ctypes Win32 消息按真实点选/按键顺序驱动——(a) 鼠标点选
         （CB_SHOWDROPDOWN + ComboLBox 上 WM_MOUSEMOVE/LBUTTONDOWN/LBUTTONUP）、
         (b) 键盘（F4 开 + 方向键 + 回车）、(c) 手输+回车、(d) 手输+Tab；断言
         框内文字、ui_settings.txt 字节、绘图区像素差（chart 子控件 PrintWindow
         前后比对）三件套；另断言越界夹紧、非法输入回退+提示行、重启恢复回显
         （顺带覆盖 1.2.0.0 的两个隐藏缺陷：SelectionChangeCommitted 时 Text 是
         旧值导致点选无效；非快捷档记住值在句柄创建时回显丢失）。
    E1-12 的窗口/界面标题断言随 §11.7 更名为「观澜 · 中美利率与 CPI + 深证成指」
    E1-17 增加 M3 用例：ui_settings.txt 写不进时缩放提示行说明「未能记住」
         （dump 的 scale_hint），内存值继续生效
    E1-21 变异 ⑥（§11.9）：SelectionChangeCommitted 退回读编辑框旧文本 →
         E1-24 变红（a 鼠标点选用例），其余仍绿；变异③（默认倍率改 1/100）也让
         E1-24 红（基线默认档断言）；变异①（不画指数曲线）不影响 E1-24——
         EnsureYRange 仍把 收盘×k 计入纵轴，比例变化照样重排网格与四条曲线，
         像素断言仍大变（实测保持绿）

所有 exe 运行都带 --data-dir 临时目录（不写真实 %LOCALAPPDATA%），
截图/重建副本不写 dist/。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import calendar
import ctypes
import ctypes.wintypes
import datetime as dt
import hashlib
import json
import math
import os
import shutil
import struct
import subprocess
import sys
import tempfile
import time
import winreg
import zlib

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(PROJ, "scripts"))
import build_workbook as bw  # noqa: E402  与工作簿同一套数据展开口径

EXE = os.path.join(PROJ, "dist", "观澜.exe")
WORKBOOK = os.path.join(PROJ, "观澜.xlsx")
SHOTS = os.path.join(PROJ, "scratch", "exe", "v1")
SHOTS_INDEX = os.path.join(PROJ, "scratch", "exe", "sz")
SZ_CSV = os.path.join(PROJ, "data", "raw", "sz_index_399001_daily.csv")
PS = r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"
SERIES = ["中国利率", "中国CPI同比", "美国联邦基金利率", "美国CPI同比"]
SERIES_KEYS = ["cn_rate", "cn_cpi", "us_ff", "us_cpi"]
ALLOWED_ASSEMBLIES = {
    "mscorlib", "System", "System.Core", "System.Drawing", "System.Windows.Forms",
}
# §11：第五条曲线「深证成指」颜色 #7C3AED（violet-600，Theme.SzIndex）
SZ_RGB = (124, 58, 237)


# ---------------------------------------------------------------- 基础工具
def run(args, timeout=90):
    """直接运行 exe（args 均为原样字符串，调用方负责用原生 Windows 路径）。"""
    p = subprocess.run([EXE] + list(args), capture_output=True, cwd=PROJ, timeout=timeout)
    return p


def dump(args, data_dir, timeout=90):
    p = run(["--data-dir", data_dir, "--dump-state"] + list(args), timeout=timeout)
    assert p.returncode == 0, "dump-state 退出码 %d: %r" % (p.returncode, p.stderr[-300:])
    return json.loads(p.stdout.decode("utf-8"))


def sha256_file(path):
    with open(path, "rb") as f:
        return hashlib.sha256(f.read()).hexdigest()


def mkdata():
    d = tempfile.mkdtemp(prefix="cnus_exe_data_")
    return d


# ---------------------------------------------------------------- PNG 解码（纯 stdlib）
def read_png(path):
    data = open(path, "rb").read()
    if data[:8] != b"\x89PNG\r\n\x1a\n":
        raise ValueError("not png")
    pos = 8
    w = h = bd = ct = None
    idat = b""
    while pos < len(data):
        ln = struct.unpack(">I", data[pos:pos + 4])[0]
        typ = data[pos + 4:pos + 8]
        chunk = data[pos + 8:pos + 8 + ln]
        pos += 12 + ln
        if typ == b"IHDR":
            w, h, bd, ct = struct.unpack(">IIBB", chunk[:10])
        elif typ == b"IDAT":
            idat += chunk
    if bd != 8 or ct not in (2, 6):
        raise ValueError("unsupported png bitdepth/colortype: %s/%s" % (bd, ct))
    raw = zlib.decompress(idat)
    nch = {2: 3, 6: 4}[ct]
    stride = w * nch
    out = bytearray(w * h * nch)
    prev = bytearray(stride)
    ptr = 0
    for y in range(h):
        f = raw[ptr]
        ptr += 1
        line = bytearray(raw[ptr:ptr + stride])
        ptr += stride
        if f == 1:
            for i in range(nch, stride):
                line[i] = (line[i] + line[i - nch]) & 255
        elif f == 2:
            for i in range(stride):
                line[i] = (line[i] + prev[i]) & 255
        elif f == 3:
            for i in range(stride):
                a = line[i - nch] if i >= nch else 0
                line[i] = (line[i] + ((a + prev[i]) >> 1)) & 255
        elif f == 4:
            for i in range(stride):
                a = line[i - nch] if i >= nch else 0
                b = prev[i]
                c = prev[i - nch] if i >= nch else 0
                pp = a + b - c
                pa, pb, pc = abs(pp - a), abs(pp - b), abs(pp - c)
                pr = a if (pa <= pb and pa <= pc) else (b if pb <= pc else c)
                line[i] = (line[i] + pr) & 255
        out[y * stride:(y + 1) * stride] = line
        prev = line
    return w, h, nch, bytes(out)


def count_color(png, rgb, rect=None):
    """rect=(x0,y0,x1,y1) 时只统计该区域（像素坐标，含边界）。"""
    w, h, nch, px = png
    if nch == 4:
        pat = bytes([rgb[0], rgb[1], rgb[2], 255])
    else:
        pat = bytes([rgb[0], rgb[1], rgb[2]])
    if rect is None:
        return px.count(pat)
    x0, y0, x1, y1 = rect
    x0 = max(0, x0); y0 = max(0, y0); x1 = min(w, x1); y1 = min(h, y1)
    stride = w * nch
    n = 0
    for y in range(y0, y1):
        row = px[y * stride + x0 * nch: y * stride + x1 * nch]
        n += row.count(pat)
    return n


SERIES_RGB = {"中国利率": (194, 65, 12), "中国CPI同比": (183, 121, 31),
              "美国联邦基金利率": (29, 78, 216), "美国CPI同比": (3, 105, 161)}


# ---------------------------------------------------------------- HKCU 快照
def hkcu_keys(max_depth=3):
    keys = set()
    roots = []
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, "") as k:
        i = 0
        while True:
            try:
                sub = winreg.EnumKey(k, i)
                i += 1
            except OSError:
                break
            roots.append(sub)
            keys.add(sub)
    stack = [(r, 1) for r in roots]
    while stack:
        path, depth = stack.pop()
        if depth > max_depth or path.startswith("Software\\Classes\\"):
            continue
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
                i = 0
                while True:
                    try:
                        sub = winreg.EnumKey(k, i)
                        i += 1
                    except OSError:
                        break
                    child = path + "\\" + sub
                    keys.add(child)
                    stack.append((child, depth + 1))
        except OSError:
            pass
    return keys


MUI_PATHS = [
    r"Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\MuiCache",
    r"Software\Microsoft\Windows NT\CurrentVersion\AppCompatFlags\Compatibility Assistant\Store",
]


def mui_values():
    vals = {}
    for path in MUI_PATHS:
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
                i = 0
                while True:
                    try:
                        name, value, _t = winreg.EnumValue(k, i)
                        i += 1
                    except OSError:
                        break
                    vals[path + "\\" + name] = str(value)
        except OSError:
            pass
    return vals


# ---------------------------------------------------------------- 步骤
def step_builtin_vs_csv(rep):
    exp = bw.load_all(os.path.join(PROJ, "data", "raw"))
    months = exp["months"]
    d = mkdata()
    st = dump([], d)
    t = st["table"]
    exp_months = [m.isoformat()[:7] for m in months]
    ok = st["months_count"] == len(months) == 442
    ok = ok and t["months"] == exp_months
    per = {}
    for si, key in enumerate(SERIES_KEYS):
        got, want = t[SERIES[si]], exp[key]
        mism = 0
        first_bad = None
        for i in range(len(exp_months)):
            g = got[i]
            w = want[i]
            if (g is None) != (w is None) or (g is not None and abs(g - w) > 1e-9):
                mism += 1
                if first_bad is None:
                    first_bad = "row %d (%s): exe %r vs csv %r" % (i + 2, exp_months[i], g, w)
        per[SERIES[si]] = {"points": sum(1 for v in got if v is not None),
                           "mismatches": mism, "first_bad": first_bad}
        ok = ok and mism == 0
    rep["builtin_vs_csv"] = {"csv_months": len(exp_months), "exe_months": st["months_count"],
                             "series": per, "PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok, exp, exp_months


def step_builtin_vs_workbook(rep, exp, exp_months):
    from openpyxl import load_workbook
    wb = load_workbook(WORKBOOK, read_only=True, data_only=True)
    ws = wb["数据"]
    rows = []
    for r in ws.iter_rows(min_row=2, max_col=5, values_only=True):
        if r[0] is None:
            break
        rows.append(r)
    wb.close()
    ok = len(rows) == len(exp_months)
    per = {}
    for si, key in enumerate(SERIES_KEYS):
        mism = 0
        first_bad = None
        for i, row in enumerate(rows):
            m = row[0].date() if isinstance(row[0], dt.datetime) else row[0]
            if m.isoformat()[:7] != exp_months[i]:
                mism += 1
                if first_bad is None:
                    first_bad = "row %d month %s vs %s" % (i + 2, m, exp_months[i])
                continue
            g = row[1 + si]
            w = exp[key][i]
            if (g is None) != (w is None) or (g is not None and abs(float(g) - w) > 1e-9):
                mism += 1
                if first_bad is None:
                    first_bad = "row %d (%s): sheet %r vs csv %r" % (i + 2, exp_months[i], g, w)
        per[SERIES[si]] = {"mismatches": mism, "first_bad": first_bad}
        ok = ok and mism == 0
    rep["builtin_vs_workbook"] = {"workbook_rows": len(rows), "series": per, "PASS": ok}
    return ok


def step_add_delete(rep):
    d = mkdata()
    st0 = dump([], d)
    p0 = {k: st0["series"][k]["points"] for k in SERIES}
    cards0 = st0["cards"]
    st1 = dump(["--add", "2026-11;3.10;1.23;4.00;2.85"], d)
    p1 = {k: st1["series"][k]["points"] for k in SERIES}
    ok = st1["months_count"] == st0["months_count"] + 1
    ok = ok and all(p1[k] == p0[k] + 1 for k in SERIES)
    ok = ok and st1["cards"] != cards0
    ok = ok and st1["cards"][0]["value_text"] == "3.10" and st1["cards"][0]["month_text"] == "最新 2026-11"
    ok = ok and st1["window_text"] == "1990-01 ~ 2026-11"
    user_file = os.path.join(d, "user_data.csv")
    ok = ok and os.path.exists(user_file)
    # 重启后仍在（不带 --add 再 dump）
    st2 = dump([], d)
    persisted = st2["months_count"] == 443 and {k: st2["series"][k]["points"] for k in SERIES} == p1
    ok = ok and persisted
    # 删除后还原
    st3 = dump(["--delete-month", "2026-11"], d)
    restored = (st3["months_count"] == 442
                and {k: st3["series"][k]["points"] for k in SERIES} == p0
                and st3["cards"] == cards0)
    ok = ok and restored
    rep["add_delete"] = {
        "points_before": p0, "points_after_add": p1,
        "card0_before": cards0[0], "card0_after_add": st1["cards"][0],
        "window_after_add": st1["window_text"],
        "persisted_after_restart": persisted, "restored_after_delete": restored,
        "user_file": os.path.basename(user_file), "PASS": ok,
    }
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_hidden(rep):
    d = mkdata()
    st = dump(["--hidden", "中国利率"], d)
    s = st["series"]
    ok = (s["中国利率"]["points"] == 0 and s["中国利率"]["visible"] is False
          and s["中国利率"]["last_month"] is None)
    ok = ok and all(s[k]["points"] == 442 for k in ["中国CPI同比", "美国联邦基金利率"])
    ok = ok and s["美国CPI同比"]["points"] == 440
    rep["hidden"] = {"series": {k: {"points": s[k]["points"], "visible": s[k]["visible"]}
                                for k in SERIES}, "PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


def month_add(ym, n):
    y, m = int(ym[:4]), int(ym[5:7])
    t = y * 12 + (m - 1) + n
    return "%04d-%02d" % (t // 12, t % 12 + 1)


def step_windows(rep, exp, exp_months):
    last_data = None
    for i in range(len(exp_months) - 1, -1, -1):
        if any(exp[k][i] is not None for k in SERIES_KEYS):
            last_data = exp_months[i]
            break
    first = exp_months[0]
    cases = [
        ("all", "%s ~ %s" % (first, last_data)),
        ("10y", "%s ~ %s" % (month_add(last_data, -119), last_data)),
        ("5y", "%s ~ %s" % (month_add(last_data, -59), last_data)),
        ("3y", "%s ~ %s" % (month_add(last_data, -35), last_data)),
        ("1y", "%s ~ %s" % (month_add(last_data, -11), last_data)),
        ("2000", "2000-01 ~ %s" % last_data),
    ]
    d = mkdata()
    per = {}
    ok = True
    for view, want in cases:
        st = dump(["--view", view], d)
        per[view] = {"expected": want, "actual": st["window_text"]}
        ok = ok and st["window_text"] == want
    # 自定义起止：非 1 日日期按月对齐
    st = dump(["--view", "custom", "--from", "2020-03-15", "--to", "2024-07-02"], d)
    ok = ok and st["window_text"] == "2020-03 ~ 2024-07"
    per["custom_non_1st_day"] = {"expected": "2020-03 ~ 2024-07", "actual": st["window_text"]}
    st = dump(["--view", "custom", "--from", "2020-03", "--to", "2024-07"], d)
    ok = ok and st["window_text"] == "2020-03 ~ 2024-07"
    per["custom_plain_ym"] = {"expected": "2020-03 ~ 2024-07", "actual": st["window_text"]}
    rep["windows"] = {"last_data_month": last_data, "cases": per, "PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


def _plant_online_snapshot(d, extra_row):
    """往数据目录预置一份合法的联网快照（online_data.csv + online_meta.json）。
    只为离线验证「快照到达后默认起止跟随」（无 --update-now → 无头 dump 不联网），
    与 exe 的落盘/校验契约（SnapshotCsv/OnlineMeta）逐项对齐。"""
    lines = open(os.path.join(PROJ, "data", "merged", "builtin.csv"), "rb") \
        .read().decode("utf-8").rstrip("\n").split("\n")
    lines.append(extra_row)
    data = ("\n".join(lines) + "\n").encode("utf-8")
    meta = json.dumps({
        "schema": 1,
        "generated_at": "2026-12-01T10:17:03Z",
        "source_commit": "d" * 40,
        "rows": len(lines) - 1,
        "last_month": lines[-1].split(",")[0],
        "data_sha256": hashlib.sha256(data).hexdigest(),
        "fetch": {"cn_ok": True, "us_ok": True},
        "notes": [],
    }, ensure_ascii=False, indent=2).encode("utf-8")
    with open(os.path.join(d, "online_data.csv"), "wb") as f:
        f.write(data)
    with open(os.path.join(d, "online_meta.json"), "wb") as f:
        f.write(meta)


def step_custom_defaults(rep, exp, exp_months):
    """E1-11（收尾修订）：「自定义起/止」默认值跟随当前生效数据（经 --view custom
    不带 --from/--to 观察，窗口文字即默认起止）；MinDate<=Value<=MaxDate 由每步
    dump 成功（rc 0）保证——DateTimePicker 赋越界值会抛异常、退出码非 0。"""
    last_data = None
    for i in range(len(exp_months) - 1, -1, -1):
        if any(exp[k][i] is not None for k in SERIES_KEYS):
            last_data = exp_months[i]
            break

    def default_window(last_ym):
        return "%s ~ %s" % (month_add(last_ym, -119), last_ym)

    per = {}
    ok = True

    # 1) 内置数据：默认 = 末月-119 ~ 末月（与「近10年」预设同口径的十年窗口）
    d = mkdata()
    st = dump(["--view", "custom"], d)
    want = default_window(last_data)
    per["builtin"] = {"expected": want, "actual": st["window_text"]}
    ok = ok and st["window_text"] == want and st["view"] == "custom"
    shutil.rmtree(d, ignore_errors=True)

    # 2) 添加数据（末月前进）：默认止跟随到新末月
    d = mkdata()
    st = dump(["--add", "2026-12;3.2;;;", "--view", "custom"], d)
    want = default_window("2026-12")
    per["after_add"] = {"expected": want, "actual": st["window_text"]}
    ok = ok and st["window_text"] == want
    shutil.rmtree(d, ignore_errors=True)

    # 3) 在线快照到达（预置合法落盘文件，不联网）：默认止跟随到快照末月
    d = mkdata()
    _plant_online_snapshot(d, "2026-11,3.10,0.9,3.88,2.9")
    st = dump(["--view", "custom"], d)
    want = default_window("2026-11")
    per["after_online_snapshot"] = {"expected": want, "actual": st["window_text"],
                                    "months": st["months_count"], "network": "none"}
    ok = ok and st["window_text"] == want and st["months_count"] == 443

    # 4) 同目录再补录（快照之上）：默认止跟随到补录月
    st = dump(["--add", "2026-12;3.2;;;", "--view", "custom"], d)
    want = default_window("2026-12")
    per["snapshot_plus_add"] = {"expected": want, "actual": st["window_text"]}
    ok = ok and st["window_text"] == want

    # 5) 恢复内置数据（--reset-user-data：删快照 + 清补录）：默认回到内置口径
    st = dump(["--reset-user-data", "--view", "custom"], d)
    want = default_window(last_data)
    per["after_reset"] = {"expected": want, "actual": st["window_text"],
                          "months": st["months_count"]}
    ok = ok and st["window_text"] == want and st["months_count"] == 442
    shutil.rmtree(d, ignore_errors=True)

    # 6) 界外月份（手写补录 2099-01..2100-06，后 6 个月越过 MaxDate 2099-12）：
    #    默认止被夹回 2099-12（若未夹回，窗口会含 2100-06）；rc 0 即未抛异常
    d = mkdata()
    rows = ["month,cn_rate,cn_cpi,us_ff,us_cpi"]
    y, m = 2099, 1
    for _i in range(18):
        rows.append("%04d-%02d,1.0,,," % (y, m))
        m += 1
        if m > 12:
            y, m = y + 1, 1
    with open(os.path.join(d, "user_data.csv"), "wb") as f:
        f.write(("\r\n".join(rows) + "\r\n").encode("utf-8"))
    st = dump(["--view", "custom"], d)
    per["beyond_maxdate_clamped"] = {"expected": "2099-01 ~ 2099-12",
                                     "actual": st["window_text"]}
    ok = ok and st["window_text"] == "2099-01 ~ 2099-12"
    shutil.rmtree(d, ignore_errors=True)

    # 7) 用户已指定（--from/--to）且数据变化：不被默认值重置
    d = mkdata()
    st = dump(["--add", "2026-12;3.2;;;", "--view", "custom",
               "--from", "2020-03", "--to", "2024-07"], d)
    per["user_specified_not_reset"] = {"expected": "2020-03 ~ 2024-07",
                                       "actual": st["window_text"]}
    ok = ok and st["window_text"] == "2020-03 ~ 2024-07"
    shutil.rmtree(d, ignore_errors=True)

    # 8)（独审 Minor）显式 --from/--to 恰等于默认值：同样计为「已设定」。
    #    WinForms 只在值实际变化时触发 ValueChanged，恰等于默认值时事件不来——
    #    修复前该侧 touched 为 false，同会话内数据再前进（交互模式点「更新数据」）
    #    后会被默认值跟随移走。无头路径取数/补录（--update-now、--add）都在窗口
    #    创建前装配数据，同一次运行内无法复现「之后再前进」，故以 dump 暴露的
    #    touched 标志断言前半段；后半段（touched 侧不被 SyncCustomDefaults 重置）
    #    由上面 2)–5)、7) 各用例覆盖（默认跟随恰好只发生在未设定的一侧）。
    #    窗口文字 == 默认窗口同时自证「给的值恰等于默认」（事件确实不会来）。
    d = mkdata()
    exp_from, exp_to = month_add(last_data, -119), last_data
    st = dump(["--view", "custom", "--from", exp_from, "--to", exp_to], d)
    want_eq = default_window(last_data)
    per["explicit_equal_default_touched"] = {
        "from": exp_from, "to": exp_to,
        "expected_window": want_eq, "actual_window": st["window_text"],
        "from_touched": st["custom_from_touched"], "to_touched": st["custom_to_touched"],
    }
    ok = ok and (st["window_text"] == want_eq
                 and st["custom_from_touched"] is True
                 and st["custom_to_touched"] is True)
    shutil.rmtree(d, ignore_errors=True)

    rep["custom_defaults"] = {
        "rule": "止=当前数据末月；起=止-119 个月（近10年同口径）；夹在 1990-01~2099-12；已设定侧不重置",
        "last_data_month": last_data, "cases": per, "PASS": ok,
    }
    return ok


def step_assemblies(rep):
    cmd = ("[Reflection.Assembly]::ReflectionOnlyLoadFrom('%s')."
           "GetReferencedAssemblies() | ForEach-Object { $_.Name }" % EXE.replace("'", "''"))
    p = subprocess.run([PS, "-NoProfile", "-Command", cmd], capture_output=True, timeout=60)
    names = [n for n in p.stdout.decode("utf-8", "replace").split() if n.strip()]
    extra = [n for n in names if n not in ALLOWED_ASSEMBLIES]
    rep["assemblies"] = {"referenced": names, "extra_non_system": extra,
                         "ps_rc": p.returncode, "PASS": p.returncode == 0 and not extra}
    return rep["assemblies"]["PASS"]


def step_no_pollution(rep):
    copydir = tempfile.mkdtemp(prefix="cnus_exe_copy_")
    exe_copy = os.path.join(copydir, "观澜.exe")
    shutil.copy2(EXE, exe_copy)

    def snap_files():
        out = []
        for root, _dirs, files in os.walk(copydir):
            for f in files:
                p = os.path.join(root, f)
                out.append((os.path.relpath(p, copydir), os.path.getsize(p)))
        return sorted(out)

    files_before = snap_files()
    keys_before = hkcu_keys()
    mui_before = mui_values()

    d = mkdata()
    shot = os.path.join(tempfile.mkdtemp(prefix="cnus_shot_"), "run.png")
    p = subprocess.run([exe_copy, "--data-dir", d, "--add", "2026-11;1.0;1.0;1.0;1.0",
                        "--screenshot", shot], capture_output=True, cwd=copydir, timeout=90)
    files_after = snap_files()
    keys_after = hkcu_keys()
    mui_after = mui_values()
    new_keys = sorted(set(keys_after) - set(keys_before))
    new_mui = {k: v for k, v in mui_after.items() if k not in mui_before}
    stem = "观澜"
    relevant = [k for k in new_keys if stem in k or "CnUs" in k]
    relevant += [k for k, v in new_mui.items() if stem in k or stem in v]
    ok = (p.returncode == 0 and files_after == files_before
          and os.path.exists(os.path.join(d, "user_data.csv"))
          and not relevant)
    rep["no_pollution"] = {
        "exe_rc": p.returncode,
        "files_unchanged_in_exe_dir": files_after == files_before,
        "user_data_in_data_dir": os.path.exists(os.path.join(d, "user_data.csv")),
        "hkcu_new_keys_total": new_keys,
        "hkcu_new_values": new_mui,
        "relevant_new_entries": relevant,
        "PASS": ok,
    }
    shutil.rmtree(copydir, ignore_errors=True)
    shutil.rmtree(d, ignore_errors=True)
    shutil.rmtree(os.path.dirname(shot), ignore_errors=True)
    return ok


def step_rebuild(rep):
    tmp = tempfile.mkdtemp(prefix="cnus_rebuild_")
    out = os.path.join(tmp, "rebuilt.exe")
    p = subprocess.run([sys.executable, os.path.join(PROJ, "scripts", "build_exe.py"),
                        "--out", out], capture_output=True, cwd=PROJ, timeout=180)
    ok = p.returncode == 0 and os.path.exists(out)
    detail = {"build_rc": p.returncode, "built": os.path.exists(out)}
    if ok:
        d1, d2 = mkdata(), mkdata()
        st1 = dump([], d1)
        st2 = json.loads(subprocess.run(
            [out, "--data-dir", d2, "--dump-state"], capture_output=True, timeout=90
        ).stdout.decode("utf-8"))
        for st in (st1, st2):
            st.pop("data_dir", None)
        ok = st1 == st2
        detail["dump_states_equal"] = ok
        detail["dist_sha256"] = sha256_file(EXE)
        detail["rebuilt_sha256"] = sha256_file(out)
        detail["sha256_note"] = "csc 每次编译 MVID/时间戳不同，字节级不等，功能态比对一致"
        shutil.rmtree(d1, ignore_errors=True)
        shutil.rmtree(d2, ignore_errors=True)
    rep["rebuild"] = detail | {"PASS": ok}
    shutil.rmtree(tmp, ignore_errors=True)
    return ok


# ---------------------------------------------------------------- 改名「观澜」验收（REQUIREMENTS §7）
def step_rename(rep):
    """T1 用户可见名称全部写「观澜」；T3 默认数据目录名保持旧名不变。"""
    detail = {}

    # T1：dump-state 的 exe 字段（程序名换成「观澜」，版本串原样保留）
    d = mkdata()
    st = dump([], d)
    exe_field = st["exe"]
    detail["dump_exe_field"] = exe_field
    ok = exe_field.startswith("观澜 ") and "1.2.1（第3段·深证成指）" in exe_field

    # 独审（测试覆盖缺口2）：窗口/界面标题从已构建 exe 运行时读回——
    # window_text 是区间串（如「近5年」）不是窗体 Text，dist 与源码脱节时
    # 只有源码文本断言会漏检。字段缺失（旧 exe）时同样转红。
    detail["dump_form_title"] = st.get("form_title")
    detail["dump_ui_title"] = st.get("ui_title")
    ok = ok and st.get("form_title") == "观澜 · 中美利率与 CPI + 深证成指"
    ok = ok and st.get("ui_title") == "观澜 · 中美利率与 CPI + 深证成指"
    shutil.rmtree(d, ignore_errors=True)

    # T1：exe 文件属性（右键→属性→详细信息）读数
    cmd = ("[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; "
           "$vi=(Get-Item -LiteralPath '%s').VersionInfo; "
           "[ordered]@{ProductName=$vi.ProductName;FileDescription=$vi.FileDescription;"
           "OriginalFilename=$vi.OriginalFilename;InternalName=$vi.InternalName;"
           "FileVersion=$vi.FileVersion;ProductVersion=$vi.ProductVersion} | ConvertTo-Json"
           % EXE.replace("'", "''"))
    p = subprocess.run([PS, "-NoProfile", "-Command", cmd], capture_output=True, timeout=60)
    vi = {}
    try:
        vi = json.loads(p.stdout.decode("utf-8", "replace"))
    except Exception:
        vi = {"raw": p.stdout.decode("utf-8", "replace")[-200:],
              "stderr": p.stderr.decode("utf-8", "replace")[-200:]}
    if not isinstance(vi, dict):
        vi = {"raw": str(vi)}
    detail["version_info"] = vi
    ok = ok and p.returncode == 0
    ok = ok and vi.get("ProductName") == "观澜"
    ok = ok and vi.get("FileDescription") == "观澜 · 中美利率与 CPI + 深证成指"
    ok = ok and vi.get("OriginalFilename") == "观澜.exe"

    # T1：窗口标题、界面左上标题、用法头（源码取值——运行读数见 dump/截图）
    with open(os.path.join(PROJ, "app", "MainForm.cs"), encoding="utf-8") as f:
        src_main = f.read()
    with open(os.path.join(PROJ, "app", "Program.cs"), encoding="utf-8") as f:
        src_prog = f.read()
    ok = ok and 'Text = "观澜 · 中美利率与 CPI + 深证成指";' in src_main
    ok = ok and '_lblTitle.Text = "观澜 · 中美利率与 CPI + 深证成指";' in src_main
    ok = ok and '"观澜.exe [选项]' in src_prog
    # §11 A9：脚注第三行尾部「数据截至 某日（联网更新/内置）。」后缀的源码口径
    # （行为断言在 exe_online_test 的 sz 各场景：dump 的 index.source 与 foot3_text 矩形）
    ok = ok and '" 数据截至 "' in src_main
    ok = ok and '(_indexFromDownload ? "联网更新" : "内置")' in src_main
    # §11.7 B 段：README 与设计文档标题随窗口标题更名（数据目录名 T3 不动）
    with open(os.path.join(PROJ, "README.md"), encoding="utf-8") as f:
        readme_first = f.readline().strip()
    with open(os.path.join(PROJ, "docs", "DESIGN.md"), encoding="utf-8") as f:
        design_first = f.readline().strip()
    ok = ok and readme_first == "# 观澜 · 中美利率与 CPI + 深证成指（exe 单文件程序 + Excel 工作簿）"
    ok = ok and design_first == "# 设计说明（观澜 · 中美利率与 CPI + 深证成指工作簿）"
    ok = ok and "中美利率与CPI四曲线" in src_prog   # T3：数据目录名保持不动

    # 独审（测试覆盖缺口2c）：用法头从已构建 exe 运行时读回——未知参数触发
    # UsageException → stderr 输出用法全文、退出码 2（参数解析先于数据目录/窗口，
    # 不触碰 %LOCALAPPDATA%）。Console.Error 未设 UTF-8，重定向时按系统代码页写，
    # 须按 GBK 解码。
    p_usage = run(["--__no_such_option__"])
    err_gbk = p_usage.stderr.decode("gbk", "replace")
    detail["usage_head_runtime"] = {
        "rc": p_usage.returncode,
        "has_usage_head": "观澜.exe [选项]" in err_gbk,
        "stderr_first_line": err_gbk.splitlines()[0] if err_gbk else "",
    }
    ok = ok and p_usage.returncode == 2 and "观澜.exe [选项]" in err_gbk

    # T3：默认数据目录名保持旧名（%LOCALAPPDATA%\中美利率与CPI四曲线）
    ok = ok and '"中美利率与CPI四曲线"' in src_prog
    ok = ok and "%LOCALAPPDATA%\\\\中美利率与CPI四曲线" in src_prog
    detail["data_dir_default_kept_old_name"] = (
        '"中美利率与CPI四曲线"' in src_prog
        and "%LOCALAPPDATA%\\\\中美利率与CPI四曲线" in src_prog)

    rep["rename"] = detail | {"PASS": ok}
    return ok


# ---------------------------------------------------------------- 文件属性版本号（§8 U6）
def step_version(rep):
    """E1-13（§8 U6；§11.9 升版）：exe 文件属性 FileVersion / ProductVersion ==
    1.2.1.0，与程序内「观澜 1.2.1」（dump-state 的 exe 字段）一致。"""
    cmd = ("[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; "
           "$vi=(Get-Item -LiteralPath '%s').VersionInfo; "
           "[ordered]@{FileVersion=$vi.FileVersion;ProductVersion=$vi.ProductVersion} | ConvertTo-Json"
           % EXE.replace("'", "''"))
    p = subprocess.run([PS, "-NoProfile", "-Command", cmd], capture_output=True, timeout=60)
    vi = {}
    try:
        vi = json.loads(p.stdout.decode("utf-8", "replace"))
    except Exception:
        vi = {"raw": p.stdout.decode("utf-8", "replace")[-200:],
              "stderr": p.stderr.decode("utf-8", "replace")[-200:]}
    if not isinstance(vi, dict):
        vi = {"raw": str(vi)}
    ok = (p.returncode == 0
          and vi.get("FileVersion") == "1.2.1.0"
          and vi.get("ProductVersion") == "1.2.1.0")
    rep["version"] = vi | {"PASS": ok}
    return ok


# ---------------------------------------------------------------- exe 图标（§9 V1）
def _parse_argb_hex(s):
    """'AARRGGBB,AARRGGBB,...'（Color.ToArgb().ToString('X8')）→ [(A,R,G,B), ...]"""
    out = []
    for tok in s.split(","):
        tok = tok.strip()
        if len(tok) != 8:
            raise ValueError("bad pixel token %r" % tok[:20])
        v = int(tok, 16)
        out.append(((v >> 24) & 255, (v >> 16) & 255, (v >> 8) & 255, v & 255))
    return out


def _ico_frame_argb(ico_path, want):
    """纯 stdlib 读 ICO 指定尺寸帧的像素，返回 {"px", "frames", "format"}。

    px 为 [(A,R,G,B), ...]（行优先）；frames 为目录帧清单（如 "16p 20p ... 256p"，
    p=PNG 条目 / b=BMP 条目）；format 为所选帧格式。
    不走 GDI+（`New-Object Icon(ico,32,32)`）：实测它在 Pillow 全 PNG 帧的 ICO 上
    选帧/透明语义错乱（与真帧 1024 点全不一致、请求 256 返回 128×128），属选帧级
    错误而非可阈值化的转换差异；exe 侧仍走系统 ExtractAssociatedIcon（V1 语义）。
    """
    data = open(ico_path, "rb").read()
    if data[:4] != b"\x00\x00\x01\x00":
        raise ValueError("not an ico: %r" % ico_path)
    n = struct.unpack("<H", data[4:6])[0]
    entries = []
    for i in range(n):
        off = 6 + 16 * i
        w, h, _colors, _r, _planes, _bpp, size, offset = struct.unpack(
            "<BBBBHHII", data[off:off + 16])
        w = w or 256
        h = h or 256
        is_png = data[offset:offset + 8] == b"\x89PNG\r\n\x1a\n"
        entries.append((w, h, is_png, size, offset))
    frames = ["%d%s" % (w, "p" if is_png else "b") for w, h, is_png, _s, _o in entries]
    for w, h, is_png, size, offset in entries:
        if (w, h) != (want, want):
            continue
        raw = data[offset:offset + size]
        if is_png:
            tmp = tempfile.mkdtemp(prefix="cnus_ico_frame_")
            png_path = os.path.join(tmp, "frame.png")
            try:
                with open(png_path, "wb") as f:
                    f.write(raw)
                pw, ph, nch, px = read_png(png_path)
                if (pw, ph, nch) != (want, want, 4):
                    raise ValueError("ico %d-frame png %dx%dx%d unexpected"
                                     % (want, pw, ph, nch))
                out = []
                for y in range(want):
                    for x in range(want):
                        o = (y * want + x) * 4
                        out.append((px[o + 3], px[o], px[o + 1], px[o + 2]))
                return {"px": out, "frames": frames, "format": "png"}
            finally:
                shutil.rmtree(tmp, ignore_errors=True)
        # 32bpp BMP 帧：BITMAPINFOHEADER 高 = 2×（XOR+AND），自底向上 BGRA
        bi_w, bi_h = struct.unpack("<ii", raw[4:12])
        if (bi_w, bi_h) != (want, 2 * want):
            raise ValueError("ico %d-frame bmp %dx%d unexpected" % (want, bi_w, bi_h))
        stride = want * 4
        out = []
        for y in range(want - 1, -1, -1):
            for x in range(want):
                o = 40 + y * stride + x * 4
                out.append((raw[o + 3], raw[o + 2], raw[o + 1], raw[o]))
        return {"px": out, "frames": frames, "format": "bmp32"}
    raise ValueError("ico has no %dx%d frame (frames=%s)" % (want, want, frames))


def step_icon(rep):
    """E1-14（§9 V1/V4）：dist exe 内嵌图标 == app/观澜.ico 的 32 档逐像素。

    ① PowerShell + System.Drawing：[Icon]::ExtractAssociatedIcon(exe) 非空且
    32×32（系统真实提取路径，即资源管理器/标题栏所用的图标组）；
    ② 提取位图与 ico 的 32 档（_ico_frame_argb 纯 stdlib 解码）1024 点逐点比对
    （容忍度 0——实测逐点全等；差异分布随报告落盘，非零才需要阈值辩护）；
    ③ 非全透明（alpha>0 像素数为正且占比合理：圆环图标四周留 4% 透明边距，
    不可能全实心也不可能全空）。
    """
    ps = (
        "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; "
        "Add-Type -AssemblyName System.Drawing; "
        "$ErrorActionPreference='Stop'; "
        "function DumpPx($bmp){ $sb=New-Object System.Text.StringBuilder; "
        "for($y=0;$y -lt $bmp.Height;$y++){ for($x=0;$x -lt $bmp.Width;$x++){ "
        "[void]$sb.Append($bmp.GetPixel($x,$y).ToArgb().ToString('X8')); "
        "[void]$sb.Append(',') } }; $sb.ToString().TrimEnd(',') }; "
        "$r=[ordered]@{}; "
        "$a=[System.Drawing.Icon]::ExtractAssociatedIcon('" + EXE.replace("'", "''") + "'); "
        "$r.extracted_nonnull=($null -ne $a); "
        "$r.extracted_size=''; $r.extracted_px=''; "
        "if($null -ne $a){ $ab=$a.ToBitmap(); "
        "$r.extracted_size=('{0}x{1}' -f $ab.Width,$ab.Height); "
        "if($ab.Width -eq 32 -and $ab.Height -eq 32){ $r.extracted_px=DumpPx $ab } }; "
        "$r | ConvertTo-Json"
    )
    p = subprocess.run([PS, "-NoProfile", "-Command", ps], capture_output=True, timeout=120)
    detail: dict = {"ps_rc": p.returncode}
    ok = p.returncode == 0
    data = {}
    if ok:
        try:
            data = json.loads(p.stdout.decode("utf-8", "replace"))
            ok = isinstance(data, dict)
        except Exception as e:
            ok = False
            detail["parse_error"] = repr(e)
    if not ok:
        detail["stdout_tail"] = p.stdout.decode("utf-8", "replace")[-300:]
        detail["stderr_tail"] = p.stderr.decode("utf-8", "replace")[-300:]
        rep["icon"] = detail | {"PASS": False}
        return False

    nonnull = bool(data.get("extracted_nonnull"))
    detail["extracted_nonnull"] = nonnull
    detail["extracted_size"] = data.get("extracted_size")
    # ① 提取非空且 32×32
    ok = nonnull and data.get("extracted_size") == "32x32"

    ico = os.path.normpath(os.path.join(PROJ, "app", "观澜.ico"))
    px_ico = []
    try:
        ref = _ico_frame_argb(ico, 32)
        px_ico = ref["px"]
        detail["ico_frames"] = ref["frames"]
        detail["ico_32frame_format"] = ref["format"]
        detail["ico_ref_source"] = ("stdlib-decoded ico 32 frame; GDI+ "
                                    "Icon(ico,32,32) 实测选帧错乱不可作参照")
    except Exception as e:
        ok = False
        detail["ico_ref_error"] = repr(e)
    px_exe = []
    try:
        px_exe = _parse_argb_hex(data.get("extracted_px") or "")
    except Exception as e:
        ok = False
        detail["parse_error"] = repr(e)

    n_cmp = min(len(px_exe), len(px_ico))
    exact = 0
    diff_hist = {}  # 非零 |通道差| 值 → 出现次数（A/R/G/B 四通道合计）
    max_diff = 0
    for pe, pi in zip(px_exe, px_ico):
        if pe == pi:
            exact += 1
            continue
        for ce, ci in zip(pe, pi):
            d = abs(ce - ci)
            if d:
                diff_hist[d] = diff_hist.get(d, 0) + 1
                max_diff = max(max_diff, d)
    alpha_exe = sum(1 for px in px_exe if px[0] > 0)
    alpha_ico = sum(1 for px in px_ico if px[0] > 0)
    ratio_exe = alpha_exe / len(px_exe) if px_exe else 0.0
    ratio_ico = alpha_ico / len(px_ico) if px_ico else 0.0
    detail["pixels"] = {
        "compared": n_cmp,
        "exact_equal": exact,
        "mismatch_pixels": (n_cmp - exact) if n_cmp else None,
        "channel_absdiff_hist": {str(k): v for k, v in sorted(diff_hist.items())},
        "max_channel_absdiff": max_diff,
        "exe_alpha_pos": alpha_exe, "exe_alpha_ratio": round(ratio_exe, 4),
        "ico_alpha_pos": alpha_ico, "ico_alpha_ratio": round(ratio_ico, 4),
    }
    # ② 容忍度 0：1024 点逐点 ARGB 全等
    ok = ok and n_cmp == 1024 and exact == 1024
    # ③ 非全透明：alpha>0 像素数为正、占比在合理区间（有透明边距、不可能全空/全实）
    ok = ok and 0.05 <= ratio_exe <= 0.95 and 0.05 <= ratio_ico <= 0.95
    rep["icon"] = detail | {"PASS": ok}
    return ok


def step_form_icon(rep):
    """E1-15（REQUIREMENTS §10 W2）：窗体图标（标题栏/任务栏/Alt+Tab）指纹 ==
    app/观澜.ico。dump-state 的 form_icon.sha16 = this.Icon 经 Icon.Save 回写
    字节的 sha256 前 16 位——流构造的 Icon 回写即原始 ICO 全部字节（实测
    bytediff=0），故断言 sha16 == sha256(观澜.ico 文件)[:16]、bytes == 文件
    字节数（整文件同一性，覆盖全部 10 档含 32/16 档）。size 字段只登记构造
    选档（本机 125% dpi/PerMonitorV2 下为 40x40，96dpi 机器为 32x32——
    高 DPI 由系统取合适档，属预期行为，不作断言）。
    变异（注释掉 MainForm 的 Icon = new Icon(s) 赋值）→ 回退 Form.DefaultIcon
    → 回写字节/指纹必不同，本步变红（§10 W2 的自动发现回退）。
    注：不经 Icon.ToBitmap 取像素——.NET 4.8 上全 PNG 帧 ICO 的 ToBitmap
    像素错乱（实测 1024 点全错、alpha 几乎全满；单帧 PNG ICO 直接抛异常），
    而 HICON 本身逐像素正确（GetIconInfo+GetDIBits 实测与 ICO 帧全等）。
    真实窗口 HICON 与 ICO 帧的逐像素比对（WM_GETICON + GetDIBits）见
    scratch/exe/window_icon_report.md（窗口证据，非本步职责）。"""
    d = mkdata()
    st = dump([], d)
    ico = os.path.normpath(os.path.join(PROJ, "app", "观澜.ico"))
    with open(ico, "rb") as f:
        ico_bytes = f.read()
    want = hashlib.sha256(ico_bytes).hexdigest()[:16]
    got = st.get("form_icon")
    detail = {
        "expected_sha16": want,
        "expected_bytes": len(ico_bytes),
        "got": got,
        "field_missing_is_red_too": not isinstance(got, dict),
        "note": "form_icon.sha16 == sha256(观澜.ico)[:16]；Icon.Save 回写=原始 ICO 全字节",
    }
    ok = (isinstance(got, dict)
          and got.get("sha16") == want
          and got.get("bytes") == len(ico_bytes))
    rep["form_icon"] = detail | {"PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


# ---------------------------------------------------------------- §11 深证成指（E1-16..E1-21）
def _sz_rows():
    """读 data/raw 基准文件 → [(date_str, close), ...]（按需缓存）。"""
    global _SZ_CACHE
    if _SZ_CACHE is None:
        rows = []
        with open(SZ_CSV, encoding="utf-8") as f:
            next(f)   # header: date,close
            for line in f:
                line = line.strip()
                if not line:
                    continue
                p = line.split(",")
                rows.append((p[0], float(p[1])))
        _SZ_CACHE = rows
    return _SZ_CACHE


_SZ_CACHE = None


def _sz_last_on_or_before(ym):
    """不晚于 yyyy-MM 月末的最近交易日（与 exe 悬停口径一致）。"""
    limit = ym + "-31"
    best = None
    for d, c in _sz_rows():
        if d <= limit:
            best = (d, c)
        else:
            break
    return best


def step_index_builtin(rep):
    """E1-16（§11 X1）：内置日线 == data/raw/sz_index_399001_daily.csv。
    rows / 首末日期 / 末日收盘逐值；内置态下 index.csv_sha256 与第 2 轮新增的
    index.builtin_csv_sha256 都 == 基准文件整文件 sha256（嵌入资源与文件逐字节
    同一；生效序列口径见 exe_online_test 的 sz_success/sz_equal——已下载生效时
    csv_sha256 换报下载字节 sha）；--index-date 关键日点位逐值（含非交易日回落
    与坏值退出码 2）。"""
    d = mkdata()
    st = dump([], d)
    idx = st["index"]
    per = {"rows": idx["rows"], "first_date": idx["first_date"], "last_date": idx["last_date"],
           "last_close": idx["last_close"], "error": idx["error"],
           "csv_sha256": (idx["csv_sha256"] or "")[:16],
           "builtin_csv_sha256": (idx["builtin_csv_sha256"] or "")[:16]}
    ok = (idx["rows"] == 8733
          and idx["first_date"] == "1991-04-03"
          and idx["last_date"] == "2026-12-04"
          and idx["last_close"] is not None and abs(idx["last_close"] - 10701.0591) < 1e-9
          and idx["error"] is None
          and idx["csv_sha256"] == sha256_file(SZ_CSV)
          and idx["builtin_csv_sha256"] == sha256_file(SZ_CSV))
    # 关键日（REQUIREMENTS §11.4 五源交叉核对值）：--index-date 回显该日或其最近交易日
    key_days = {
        "1994-07-20": ("1994-07-20", 1000.0000),
        "2007-10-10": ("2007-10-10", 19264.0375),
        "2015-06-12": ("2015-06-12", 18098.2743),
        "2021-02-10": ("2021-02-10", 15962.2497),
        "2026-12-04": ("2026-12-04", 10701.0591),
        "2026-12-05": ("2026-12-04", 10701.0591),   # 周六：回落到上一交易日
    }
    for day, (want_date, want_close) in key_days.items():
        stq = dump(["--index-date", day], d)
        q = stq["index"]["queried"]
        per["query_" + day] = q
        ok = ok and q is not None and q["date"] == want_date \
            and q["close"] is not None and abs(q["close"] - want_close) < 1e-9
    # 坏日期 → 用法错误，退出码 2
    p = run(["--data-dir", d, "--dump-state", "--index-date", "2026-13-99"])
    per["bad_date_rc"] = p.returncode
    ok = ok and p.returncode == 2
    rep["index_builtin"] = per | {"PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


def step_index_scale(rep):
    """E1-17（§11 X3）：缩放比例。默认 1/1000；快捷/手输（1、1/10000、0.0004、
    1/250）解析正确；越界夹紧（2→1、0.00001→1/10000）；非法（abc）回退默认；
    图例文字随倍率；记住：--index-scale 落盘 ui_settings.txt，下次启动恢复、
    显式 CLI 覆盖、坏设置文件回退默认。每用例独立数据目录（避免持久化串扰）。"""
    per = {}
    ok = True

    def one(name, arg, want_scale, want_text):
        nonlocal ok
        d = mkdata()
        args = ["--index-scale", arg] if arg is not None else []
        st = dump(args, d)
        idx = st["index"]
        got = (idx["scale"], idx["scale_text"])
        per[name] = {"input": arg, "scale": idx["scale"], "scale_text": idx["scale_text"]}
        ok = ok and abs(got[0] - want_scale) < 1e-12 and got[1] == want_text
        shutil.rmtree(d, ignore_errors=True)
        return st

    st_default = one("default", None, 0.001, "1/1000")
    ok = ok and st_default["index"]["legend_text"] == "深证成指 ×1/1000"
    per["legend_default"] = st_default["index"]["legend_text"]
    d1 = mkdata()
    st_one = dump(["--index-scale", "1"], d1)
    per["legend_one"] = st_one["index"]["legend_text"]
    per["one"] = {"input": "1", "scale": st_one["index"]["scale"],
                  "scale_text": st_one["index"]["scale_text"]}
    ok = ok and st_one["index"]["scale"] == 1.0 and st_one["index"]["scale_text"] == "1/1" \
        and st_one["index"]["legend_text"] == "深证成指 ×1/1"
    shutil.rmtree(d1, ignore_errors=True)
    one("quick_min", "1/10000", 0.0001, "1/10000")
    one("decimal", "0.0004", 0.0004, "1/2500")
    one("fraction", "1/250", 0.004, "1/250")
    one("clamp_hi", "2", 1.0, "1/1")
    one("clamp_lo", "0.00001", 0.0001, "1/10000")
    one("invalid", "abc", 0.001, "1/1000")

    # 记住（X3 持久化）：--index-scale 与 --add 同语义落盘；下次启动（纯 dump）恢复
    d = mkdata()
    st1 = dump(["--index-scale", "1/100"], d)
    settings_path = os.path.join(d, "ui_settings.txt")
    settings_bytes = open(settings_path, "rb").read() if os.path.exists(settings_path) else None
    st2 = dump([], d)
    per["persist"] = {
        "after_set": st1["index"]["scale"],
        "settings_bytes": settings_bytes,
        "restored_next_run": st2["index"]["scale"],
        "restored_text": st2["index"]["scale_text"],
    }
    ok = ok and st1["index"]["scale"] == 0.01 and st2["index"]["scale"] == 0.01 \
        and st2["index"]["scale_text"] == "1/100" and settings_bytes == b"index_scale=1/100\r\n"
    st3 = dump(["--index-scale", "0.0004"], d)
    st4 = dump([], d)
    per["persist_latest_wins"] = {"set_0.0004": st3["index"]["scale"],
                                  "restored": st4["index"]["scale"]}
    ok = ok and st4["index"]["scale"] == 0.0004 and st4["index"]["scale_text"] == "1/2500"
    st5 = dump(["--index-scale", "1"], d)
    per["cli_overrides_settings"] = st5["index"]["scale"]
    ok = ok and st5["index"]["scale"] == 1.0
    shutil.rmtree(d, ignore_errors=True)

    # 预置设置文件（手写）→ 启动恢复；坏值 → 默认
    d2 = mkdata()
    with open(os.path.join(d2, "ui_settings.txt"), "wb") as f:
        f.write(b"index_scale=1/10\r\n")
    stp = dump([], d2)
    per["planted_settings"] = stp["index"]["scale"]
    ok = ok and stp["index"]["scale"] == 0.1 and stp["index"]["scale_text"] == "1/10"
    shutil.rmtree(d2, ignore_errors=True)
    d3 = mkdata()
    with open(os.path.join(d3, "ui_settings.txt"), "wb") as f:
        f.write(b"index_scale=abc\r\n")
    stb = dump([], d3)
    per["bad_settings_falls_back"] = stb["index"]["scale"]
    ok = ok and stb["index"]["scale"] == 0.001
    shutil.rmtree(d3, ignore_errors=True)

    # M3（§11.7 独审遗留）：ui_settings.txt 写不进去时不再静默——缩放提示行
    # （scale_hint）说明「未能记住」（非模态、含完整路径与异常类型），内存值继续
    # 生效（dump 的 index.scale 即本次设置的值）；异常类型不绑定具体名字
    base_m3 = tempfile.mkdtemp(prefix="cnus_m3_")
    blocker = os.path.join(base_m3, "blocker")       # 已存在的普通文件
    with open(blocker, "wb") as f:
        f.write(b"x")
    db = blocker + "\\sub"                            # 文件的子路径 → 目录建不出来
    st_m3 = dump(["--index-scale", "1/100"], db)
    hint = st_m3.get("scale_hint") or ""
    per["write_fail_hint"] = {"scale": st_m3["index"]["scale"],
                              "scale_text": st_m3["index"]["scale_text"],
                              "scale_hint": hint,
                              "hint_has_path": db in hint}
    ok = ok and st_m3["index"]["scale"] == 0.01 and st_m3["index"]["scale_text"] == "1/100"
    ok = ok and "未能记住" in hint and "仍生效" in hint and db in hint
    ok = ok and not os.path.exists(os.path.join(db, "ui_settings.txt"))
    shutil.rmtree(base_m3, ignore_errors=True)

    rep["index_scale"] = per | {"PASS": ok}
    return ok


def step_index_card_hover(rep):
    """E1-18（§11 X4）：第五张读数卡与悬停行显示原始点位和交易日。
    卡：10,701.06（千分位 2 位小数）/ 最新 2026-12-04（不随缩放变化）。
    悬停：--hover 月 → 不晚于该月月末的最近交易日 + 原始收盘（期望值由
    data/raw 推导）；早于 1991-04-03 的月份为 null。"""
    d = mkdata()
    st = dump([], d)
    card = st["cards"][4]
    idx = st["index"]
    per = {"card": card, "index_card": {"value": idx["card_value_text"], "date": idx["card_date_text"]}}
    # 缩放不影响读数卡（S6：原始点位）
    st_s = dump(["--index-scale", "1/10"], d)
    per["card_at_scale_1_10"] = st_s["cards"][4]
    ok = (card == {"name": "深证成指", "value_text": "10,701.06", "month_text": "最新 2026-12-04"}
          and idx["card_value_text"] == "10,701.06" and idx["card_date_text"] == "最新 2026-12-04"
          and st_s["cards"][4] == card)
    shutil.rmtree(d, ignore_errors=True)

    d = mkdata()
    hover_cases = {}
    for m in ("2026-10", "2015-06", "1994-07", "1991-04", "1991-03", "1990-06"):
        sth = dump(["--hover", m], d)
        got = (sth.get("hover") or {}).get("index")
        want = _sz_last_on_or_before(m)
        if want is not None and want[0] >= "1991-04-03":
            exp = {"date": want[0], "close": want[1]}
        else:
            exp = None   # 早于序列起点 → 无数据行
        hover_cases[m] = {"expected": exp, "actual": got}
        ok = ok and got == exp
    per["hover"] = hover_cases
    # 悬停不影响四条月度系列的既有断言口径（hover.month 与 values 仍在）
    sth = dump(["--hover", "2026-10"], d)
    ok = ok and sth["hover"]["month"] == "2026-10" \
        and set(sth["hover"]["values"].keys()) == set(SERIES)
    per["hover_month_series_intact"] = True
    rep["index_card_hover"] = per | {"PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


# ---- 混色感知系列色分类（E1-19 像素证据用；比最近邻欧氏稳：后者会把 50% 的
# ---- 天蓝混色误判为紫——紫 RGB 恰在天蓝→白方向上）。抗锯齿容差依据见步骤注释。
_RAY_SERIES = [("中国利率", (194, 65, 12)), ("中国CPI同比", (183, 121, 31)),
               ("美国联邦基金利率", (29, 78, 216)), ("美国CPI同比", (3, 105, 161)),
               ("深证成指", SZ_RGB)]


def _ray_classify(p3, max_res=28.0, min_alpha=0.30):
    """把像素视为「白底 × 系列色」混色：投影到 白→色 射线，残差最小者胜出。
    纯色像素残差 0；max_res 容纳 GDI+ 抗锯齿在直线边缘的插值误差（实测混色
    像素几乎精确落在射线上）；min_alpha 排除近白背景。"""
    best, bres, balpha = None, 1e9, 0.0
    for name, c in _RAY_SERIES:
        cw = (c[0] - 255, c[1] - 255, c[2] - 255)
        pw = (p3[0] - 255, p3[1] - 255, p3[2] - 255)
        denom = float(cw[0] ** 2 + cw[1] ** 2 + cw[2] ** 2)
        alpha = (pw[0] * cw[0] + pw[1] * cw[1] + pw[2] * cw[2]) / denom
        alpha = 0.0 if alpha < 0.0 else (1.0 if alpha > 1.0 else alpha)
        proj = (255.0 + alpha * cw[0], 255.0 + alpha * cw[1], 255.0 + alpha * cw[2])
        res = math.sqrt((p3[0] - proj[0]) ** 2 + (p3[1] - proj[1]) ** 2 + (p3[2] - proj[2]) ** 2)
        if res < bres:
            best, bres, balpha = name, res, alpha
    if bres > max_res or balpha < min_alpha:
        return None, bres, balpha
    return best, bres, balpha


def _find_series_px(png, rect, want):
    w, h, nch, px = png
    x0, y0, x1, y1 = rect
    x0, y0 = max(0, x0), max(0, y0)
    x1, y1 = min(w, x1), min(h, y1)
    pts = []
    for y in range(y0, y1):
        row = y * w * nch
        for x in range(x0, x1):
            o = row + x * nch
            name, _res, _a = _ray_classify(px[o:o + 3])
            if name == want:
                pts.append((x, y))
    return pts


def _view_month_range(view, from_ym="1990-01", to_ym="2026-10"):
    """视图 → (起始月, 结束月)（与 MainForm.ComputeWindow 同口径，由内置数据末月
    2026-10 推得）。"""
    last = "2026-10"
    if view == "all":
        return "1990-01", last
    if view == "10y":
        return month_add(last, -119), last
    if view == "5y":
        return month_add(last, -59), last
    if view == "1y":
        return month_add(last, -11), last
    if view == "2000":
        return "2000-01", last
    return from_ym, to_ym


def _pick_view_dates(view, from_ym="1990-01", to_ym="2026-10"):
    """视图内可安全断言像素的交易日（从 data/raw 实际交易日取）：关键日 + 首/中/末
    各一。末月只取到上月（视图末行=末月 1 日，当月 2 日起 X 已越过绘图区右缘、且
    不在 DrawIndexSeries 的可见区间 ±1 点内——不作为像素用例）。"""
    lo, hi = _view_month_range(view, from_ym, to_ym)
    lo_prev = month_add(hi, -1)
    rows = [(d, c) for d, c in _sz_rows() if lo <= d[:7] <= lo_prev]
    picks = [d for d in ("1994-07-20", "2007-10-10", "2015-06-12", "2021-02-10")
             if lo <= d[:7] <= lo_prev]
    if rows:
        picks += [rows[0][0], rows[len(rows) // 2][0], rows[-1][0]]
    return sorted(set(picks))


def step_index_pixels(rep):
    """E1-19（§11 X2 像素证据 + 性能；M5 由「全部区间单个交易日」扩为多区间多交易日）：
    真实开窗（--screenshot 走离屏显示 + DrawToBitmap 的真实渲染路径，
    --test-endpoint http://127.0.0.1:1 保持离线）：
      ① 可见：区间（全部/近10年/近5年/近1年/自定义 2020-03~2020-08）× 交易日
         （关键日 + 视图内首/中/末实际交易日）矩阵——每个用例在该日的 X、
         Y=收盘×k（dump 的 index.queried 像素位置，与绘制共用
         EnsurePlotRect/EnsureYRange/XOf/YOf）±6px 邻域内找到第五色（#7C3AED）
         像素，且其纵向范围覆盖期望 Y；
      ② 隐藏（--index-hidden）：「全部」与「近1年」两个区间的同一邻域无第五色像素；
      ③ 性能：先预热一次（首次 OnPaint 含 JIT/字体/GDI+ 初始化，不代表稳态），
         再取稳态样本（最近一次完整 OnPaint 实测，含抽稀后的日线绘制），
         最小值 ≤ 100ms（§11「几十毫秒内」+ 高 DPI 裕量；125% DPI 实测约 40–70）。
    容差依据：±6px 邻域 = 线宽 1.5pt（96dpi 2px / 125% 2.5px）+ 每像素列抽稀桶
    的 min/max 纵向扫过（每列约 9 个交易日，量级数 px）+ 像素取整；颜色容差
    = 混色射线残差 ≤28、覆盖率 α≥0.30（抗锯齿混色向白，覆盖率低于 0.3 的
    淡边缘不算曲线本体）。"""
    os.makedirs(SHOTS_INDEX, exist_ok=True)
    # 预热一次：首次 OnPaint 含 JIT/字体/GDI+ 首用初始化，不代表稳态「一次绘制」；
    # 计时取其后样本的最小值（§11 的几十毫秒口径按稳态计）
    dw = mkdata()
    run(["--data-dir", dw, "--screenshot", os.path.join(dw, "warm.png"), "--dump-state",
         "--view", "all", "--test-endpoint", "http://127.0.0.1:1"])
    shutil.rmtree(dw, ignore_errors=True)

    views = [
        ("all", ["--view", "all"]),
        ("10y", ["--view", "10y"]),
        ("5y", ["--view", "5y"]),
        ("1y", ["--view", "1y"]),
        ("custom_2020_03_2020_08", ["--view", "custom", "--from", "2020-03", "--to", "2020-08"]),
    ]
    per = {}
    ok_all = True
    case_no = 0
    st = None
    for vname, vargs in views:
        for day in _pick_view_dates(vname) if vname != "custom_2020_03_2020_08" \
                else _pick_view_dates("custom", "2020-03", "2020-08"):
            case_no += 1
            d = mkdata()
            shot = os.path.join(SHOTS_INDEX, "px_%02d_%s_%s.png" % (case_no, vname, day))
            p = run(["--data-dir", d, "--screenshot", shot, "--dump-state",
                     "--index-date", day, "--test-endpoint", "http://127.0.0.1:1"] + vargs)
            okc = p.returncode == 0 and os.path.exists(shot)
            entry = {"rc": p.returncode}
            if okc:
                stq = json.loads(p.stdout.decode("utf-8"))
                q = stq["index"]["queried"]
                if st is None and vname == "all":
                    st = stq          # 留作性能与隐藏用例的参照
                if not q or q.get("x_pixel") is None or q.get("y_pixel") is None:
                    per["%s@%s" % (vname, day)] = {"queried": q, "PASS": False}
                    ok_all = False
                    shutil.rmtree(d, ignore_errors=True)
                    continue
                chart = stq["ui_bounds"]["chart"]
                png = read_png(shot)
                w, h = png[0], png[1]
                cx = chart[0] + q["x_pixel"]
                cy = chart[1] + q["y_pixel"]
                box = (int(cx) - 6, int(cy) - 6, int(cx) + 7, int(cy) + 7)
                pts = _find_series_px(png, box, "深证成指")
                ys = [pt[1] for pt in pts]
                covered = bool(ys) and (min(ys) - 3) <= cy <= (max(ys) + 3)
                entry = {"png_size": [w, h], "expected_point_client": [round(cx, 1), round(cy, 1)],
                         "queried_close": q["close"], "purple_px_in_box": len(pts),
                         "purple_y_range": [min(ys), max(ys)] if ys else None,
                         "expected_y_covered": covered}
                okc = ((w, h) == tuple(stq["client_size"])
                       and len(pts) >= 2 and covered)
                os.remove(shot)      # 矩阵用例的截图不留档（正式留档见 01/02 与 v1/）
            per["%s@%s" % (vname, day)] = entry | {"PASS": okc}
            ok_all = ok_all and okc
            shutil.rmtree(d, ignore_errors=True)

    # ① 的正式留档：「全部」区间 1994-07-20（与既有 01 命名一致）
    d = mkdata()
    shot = os.path.join(SHOTS_INDEX, "01_全部_第五曲线可见.png")
    args = ["--view", "all", "--index-date", "1994-07-20"]
    p = run(["--data-dir", d, "--screenshot", shot, "--dump-state"] + args
            + ["--test-endpoint", "http://127.0.0.1:1"])
    ok = p.returncode == 0 and os.path.exists(shot)
    detail = {"rc": p.returncode, "shot": shot}
    if ok:
        st = json.loads(p.stdout.decode("utf-8"))
        q = st["index"]["queried"]
        chart = st["ui_bounds"]["chart"]
        png = read_png(shot)
        w, h = png[0], png[1]
        cx = chart[0] + q["x_pixel"]
        cy = chart[1] + q["y_pixel"]
        box = (int(cx) - 6, int(cy) - 6, int(cx) + 7, int(cy) + 7)
        pts = _find_series_px(png, box, "深证成指")
        ys = [pt[1] for pt in pts]
        covered = bool(ys) and (min(ys) - 3) <= cy <= (max(ys) + 3)
        detail.update({"png_size": [w, h], "client_size": st["client_size"],
                       "expected_point_client": [round(cx, 2), round(cy, 2)],
                       "queried": q,
                       "purple_px_in_box": len(pts),
                       "purple_y_range": [min(ys), max(ys)] if ys else None,
                       "expected_y_covered": covered,
                       "paint_ms": st.get("paint_ms")})
        ok = ok and (w, h) == tuple(st["client_size"])
        ok = ok and len(pts) >= 2 and covered
    else:
        detail["stderr_tail"] = p.stderr.decode("utf-8", "replace")[-300:]
    # ② 隐藏：两个区间（全部 / 近1年）的同一邻域不再有第五色像素
    for vname, vargs, day in (("all", ["--view", "all"], "1994-07-20"),
                              ("1y", ["--view", "1y"], "2026-06-15")):
        d2 = mkdata()
        shot2 = os.path.join(SHOTS_INDEX, "02_全部_指数隐藏.png" if vname == "all"
                             else "04_近1年_指数隐藏.png")
        p2 = run(["--data-dir", d2, "--screenshot", shot2, "--dump-state",
                  "--index-date", day, "--index-hidden",
                  "--test-endpoint", "http://127.0.0.1:1"] + vargs)
        ok2 = p2.returncode == 0 and os.path.exists(shot2)
        if ok2:
            png2 = read_png(shot2)
            st2 = json.loads(p2.stdout.decode("utf-8"))
            q2 = st2["index"]["queried"]
            chart2 = st2["ui_bounds"]["chart"]
            cx2 = chart2[0] + q2["x_pixel"]
            cy2 = chart2[1] + q2["y_pixel"]
            box2 = (int(cx2) - 6, int(cy2) - 6, int(cx2) + 7, int(cy2) + 7)
            pts2 = _find_series_px(png2, box2, "深证成指")
            detail["hidden_run_" + vname] = {"visible": st2["index"]["visible"],
                                             "purple_px_in_same_box": len(pts2),
                                             "shot": shot2}
            ok2 = st2["index"]["visible"] is False and len(pts2) == 0
        ok = ok and ok2
        shutil.rmtree(d2, ignore_errors=True)

    # ③ 性能旁证：再跑四次组合运行，5 个稳态样本（首个已在预热之后）。断言取
    # 最小值 ≤ 100ms——「一次绘制」的稳态实测（机器忙时个别样本会被系统负载
    # 抬高，最小值才是绘制本身的耗时；125% DPI 空载实测约 40–70ms）
    paints = [st.get("paint_ms")] if st else []
    for _i in range(4):
        d3 = mkdata()
        p3 = run(["--data-dir", d3, "--screenshot", os.path.join(d3, "s.png"),
                  "--dump-state", "--view", "all", "--test-endpoint", "http://127.0.0.1:1"])
        if p3.returncode == 0:
            try:
                paints.append(json.loads(p3.stdout.decode("utf-8")).get("paint_ms"))
            except Exception:
                pass
        shutil.rmtree(d3, ignore_errors=True)
    paints = [v for v in paints if v is not None]
    detail["paint_ms_samples"] = paints
    if paints:
        detail["paint_ms_min"] = min(paints)
        detail["paint_ms_median"] = sorted(paints)[len(paints) // 2]
        # §11「几十毫秒内」：稳态单次绘制（样本最小值）≤ 100ms
        ok = ok and detail["paint_ms_min"] <= 100.0
    else:
        ok = False
    detail["matrix"] = per
    detail["matrix_cases"] = len(per)
    detail["matrix_all_pass"] = ok_all
    ok = ok and ok_all
    rep["index_pixels"] = detail | {"PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


# ---------------------------------------------------------------- 变异（E1-21）
# M2（§11.7 独审遗留）：横坐标独立公式与抽稀包络断言，先落在两个新步骤里
# （index_xformula / index_envelope）——期望值全部由测试侧从 data/ 的数据文件
# 独立推算，不取自 dump 的换算结果；对系统性横坐标偏移与抽稀丢包络两类缺陷
# 各设一条变异（E1-21 的 ④⑤）证明可发现。


def _builtin_rows():
    """data/merged/builtin.csv → (months, 4 系列值)（独立于 exe 的展开口径：直接读
    已生成的快照文件，与嵌入资源逐值同一由 E1-1 另行保证）。"""
    months = []
    values = [[], [], [], []]
    with open(os.path.join(PROJ, "data", "merged", "builtin.csv"), encoding="utf-8") as f:
        next(f)
        for line in f:
            line = line.strip()
            if not line:
                continue
            p = line.split(",")
            months.append(p[0])
            for si in range(4):
                t = p[1 + si].strip() if len(p) > 1 + si else ""
                values[si].append(float(t) if t else None)
    return months, values


def _month_key(ym):
    return int(ym[:4]) * 12 + int(ym[5:7]) - 1


def _row_index_of_date(months, date_str):
    """RowIndexOfDate 的独立公式（测试侧从数据文件算，不取自 dump 的换算结果）：
    月初 = 整数行；当月第 d 天 = 行 + (d−1)/当月天数；月份行缺失（补录跳月）时按
    相邻两行的月份键线性插值；早于/晚于全部行时按首/末行月份键外推。与
    app/ChartControl.cs 的实现同规则、独立实现。"""
    y, m, d = int(date_str[:4]), int(date_str[5:7]), int(date_str[8:10])
    key = y * 12 + (m - 1)
    keys = [_month_key(mo) for mo in months]
    n = len(keys)
    lo, hi = 0, n
    while lo < hi:
        mid = (lo + hi) // 2
        if keys[mid] < key:
            lo = mid + 1
        else:
            hi = mid
    i = lo
    if i < n and keys[i] == key:
        row_start = float(i)
    elif i <= 0:
        row_start = float(key - keys[0])
    elif i >= n:
        row_start = float(n - 1 + (key - keys[n - 1]))
    else:
        row_start = (i - 1) + (key - keys[i - 1]) / float(keys[i] - keys[i - 1])
    dim = calendar.monthrange(y, m)[1]
    return row_start + (d - 1) / float(dim)


def _view_span(months, values, view, from_ym=None, to_ym=None):
    """视图 → (viewStart, viewEnd)（行索引，含小数边界规则与 MainForm.ComputeWindow
    / ChartControl.ResetView 同口径的独立实现）。"""
    keys = [_month_key(mo) for mo in months]
    n = len(keys)
    last_data = next(keys[i] for i in range(n - 1, -1, -1)
                     if any(values[si][i] is not None for si in range(4)))
    if view == "custom":
        s_key = _month_key(from_ym)
        e_key = _month_key(to_ym)
    else:
        e_key = last_data
        if view == "10y":
            s_key = last_data - 119
        elif view == "5y":
            s_key = last_data - 59
        elif view == "1y":
            s_key = last_data - 11
        elif view == "2000":
            s_key = 2000 * 12
        else:               # all 及未知视图：全部行
            s_key = keys[0]
    lo, hi = 0, n
    while lo < hi:
        mid = (lo + hi) // 2
        if keys[mid] < max(s_key, keys[0]):
            lo = mid + 1
        else:
            hi = mid
    s_idx = min(lo, n - 1)
    # eIdx = IndexAtOrBefore(min(e_key, keys[-1]))
    lo2, hi2 = 0, n
    while lo2 < hi2:
        mid = (lo2 + hi2) // 2
        if keys[mid] <= min(e_key, keys[-1]):
            lo2 = mid + 1
        else:
            hi2 = mid
    e_idx = lo2 - 1
    if e_idx < 0:
        e_idx = 0
    if s_idx > e_idx:
        s_idx = e_idx
    return float(s_idx), float(max(e_idx, s_idx + 1))


def _plot_rect_float(st):
    """ComputePlotRectWith 的独立复刻（浮点，chart 本地坐标）：dump 的 ui_bounds.plot
    是 int 截断值（±1px，会让窗口外日期与像素列分桶出现假偏差），故从 dpi 与
    chart 尺寸两个原始测量值按同一公式重算浮点矩形：plotL=58s, plotR=W−16s,
    plotT=10s, plotB=H−62s（s=dpi/96）。"""
    s = st["dpi"] / 96.0
    ch = st["ui_bounds"]["chart"]
    plot_l = 58.0 * s
    plot_r = ch[2] - 16.0 * s
    plot_t = 10.0 * s
    plot_b = ch[3] - 62.0 * s
    return plot_l, plot_t, plot_r - plot_l, plot_b - plot_t


def step_index_xformula(rep):
    """E1-22（M2-a，§11.7 独审遗留）：横坐标的独立公式断言。

    期望值由测试里的独立公式从数据文件（data/merged/builtin.csv 的月份行 +
    data/raw 的交易日）算出，不取自 dump 的换算结果；绘图区矩形按同一公式从
    dpi 与 chart 尺寸独立复刻（浮点）；与 exe 的 index.queried.x_pixel 比对。
    容差：窗口内 0.5px；窗口外按 |(row−viewStart)/(viewEnd−viewStart)| 放大
    （外推位置远离绘图区时，dpi 取整的微小误差被同比放大——形状仍受检）。
    覆盖多个区间（全部/近1年/近5年/自定义宽窗/自定义窄窗/早段窄窗）× 多个
    关键日（含月初、月中、月末、序列首末日、窗口外日期）。
    该步骤可发现「RowIndexOfDate 的 (d−1) 改成 d」这类系统性横坐标偏移
    （窄窗下偏移 ~5–9px，E1-21 变异④ 证明变红）。"""
    months, values = _builtin_rows()
    per = {}
    ok = True

    def month_day_picks(ym):
        """该月的月初/月中/月末实际交易日（从 data/raw 取）。"""
        rows = [d for d, _c in _sz_rows() if d[:7] == ym]
        if not rows:
            return []
        return [rows[0], rows[len(rows) // 2], rows[-1]]

    cases = [
        ("all", None, None,
         ["1991-04-03", "1994-07-20", "2015-06-12", "2026-12-04", "1990-06-15"]
         + month_day_picks("2000-01") + month_day_picks("2015-06")),
        ("1y", None, None,
         month_day_picks("2025-12") + month_day_picks("2026-09")
         + ["1994-07-20", "2026-12-04"]),
        ("5y", None, None, month_day_picks("2022-04") + month_day_picks("2026-09")),
        ("custom_wide", "2020-03", "2024-07",
         month_day_picks("2020-03") + month_day_picks("2024-07") + ["2015-06-12"]),
        ("custom_narrow", "2026-03", "2026-10",
         month_day_picks("2026-03") + month_day_picks("2026-06") + ["2026-09-30"]),
        ("custom_early", "1991-05", "1991-10", ["1991-04-15", "1991-07-15", "1991-10-31"]),
    ]
    for vname, from_ym, to_ym, dates in cases:
        args = ["--view", "custom", "--from", from_ym, "--to", to_ym] \
            if from_ym else ["--view", vname]
        view = "custom" if from_ym else vname
        vs, ve = _view_span(months, values, view, from_ym, to_ym)
        d = mkdata()
        for day in dates:
            row = _row_index_of_date(months, day)
            stq = dump(["--index-date", day] + args, d)
            q = stq["index"]["queried"]
            if day < _sz_rows()[0][0]:
                # 早于序列首交易日：exe 如实回 queried 全 null（无数据行）——独立公式
                # 侧只断言这一契约，不做像素换算比对
                per["%s@%s" % (vname, day)] = {"queried": q,
                                               "note": "早于序列首交易日 → queried 全 null"}
                ok = ok and q is not None and q.get("date") is None \
                    and q.get("x_pixel") is None
                continue
            plot_x, _plot_y, plot_w, _plot_h = _plot_rect_float(stq)
            expected = plot_x + (row - vs) / (ve - vs) * plot_w
            got = q["x_pixel"]
            frac = abs((row - vs) / (ve - vs))
            tol = 0.5 * max(1.0, frac)      # 窗口外：dpi 取整误差同比放大
            dx = abs(expected - got)
            per["%s@%s" % (vname, day)] = {
                "expected_x": round(expected, 2), "x_pixel": got, "dx": round(dx, 3),
                "tol": round(tol, 3), "row": round(row, 4), "view": [vs, ve]}
            ok = ok and dx <= tol
        shutil.rmtree(d, ignore_errors=True)
    rep["index_xformula"] = {"cases": len(per), "tolerance_px": "0.5（窗口内；窗口外按外推比例放大）",
                             "formula": "x = plotL + (row(date) - viewStart)/(viewEnd - viewStart) * plotW；"
                                        "row(date) 与浮点绘图区矩形均独立实现自数据文件与 dump 的原始测量值",
                             "per": per, "PASS": ok}
    return ok


def _nice_step(raw):
    """NiceScale.Step 的独立实现（1/2/2.5/5 × 10^n，target=8）。"""
    if raw <= 0 or math.isnan(raw):
        return 1.0
    rough = raw / 8.0
    mag = 10.0 ** math.floor(math.log10(rough))
    norm = rough / mag
    if norm <= 1.0:
        sn = 1.0
    elif norm <= 2.0:
        sn = 2.0
    elif norm <= 2.5:
        sn = 2.5
    elif norm <= 5.0:
        sn = 5.0
    else:
        sn = 10.0
    return sn * mag


def _y_range(months, values, vs, ve, index_rows, k):
    """EnsureYRange 的独立实现（默认全可见）：窗口内四系列的值域 + 指数（收盘×k）
    的值域，含 0、6%/0.15 内边距、负刻度对齐（对齐用对齐前的步长——M1 语义）。"""
    i0 = max(0, int(math.ceil(vs)))
    i1 = min(len(months) - 1, int(math.floor(ve)))
    vmin, vmax = float("inf"), float("-inf")
    for i in range(i0, i1 + 1):
        for si in range(4):
            v = values[si][i]
            if v is not None:
                vmin = min(vmin, v)
                vmax = max(vmax, v)
    for date_int, close in index_rows:
        v = close * k
        vmin = min(vmin, v)
        vmax = max(vmax, v)
    if vmin > vmax:
        vmin, vmax = 0.0, 1.0
    if vmin > 0.0:
        vmin = 0.0
    if vmax < 0.0:
        vmax = 0.0
    padv = max((vmax - vmin) * 0.06, 0.15)
    y_min, y_max = vmin - padv, vmax + padv
    step = _nice_step(y_max - y_min)     # 对齐前
    if y_min < 0.0:
        first_tick = math.ceil(y_min / step) * step
        if first_tick >= -1e-9 and y_min <= first_tick - 0.5 * step:
            y_min = first_tick - step
    return y_min, y_max


def step_index_envelope(rep):
    """E1-23（M2-b，§11.7 独审遗留）：抽稀后的纵向包络断言——同一像素列的纵向
    跨度不因抽稀变小。

    「全部」区间真实开窗（--screenshot + --dump-state，--test-endpoint 保持离线，
    指数可见、默认倍率）：逐像素列，从数据文件独立算出落在该列的交易日集合的
    期望纵向跨度（Y(最高收盘×k) − Y(最低收盘×k)，Y 的换算与绘图共用公式但由
    测试独立实现：yMin/yMax 独立复算，含 M1 的「对齐前步长」语义），与截图中
    该列实际第五色（#7C3AED）像素的纵向跨度比较——要求不小于期望跨度减容差
    （抽稀保留每列首/min/max/末，包络应不变）。容差 5px = 线宽 1.5pt（约 2–2.5px）
    + 抗锯齿 + 与相邻列线段插值的方向性。该步骤可发现「抽稀只保留每列第一个
    点」这类丢包络缺陷（E1-21 变异⑤ 证明变红）。"""
    months, values = _builtin_rows()
    k = 0.001
    d = mkdata()
    shot = os.path.join(SHOTS_INDEX, "03_全部_抽稀包络.png")
    p = run(["--data-dir", d, "--screenshot", shot, "--dump-state", "--view", "all",
             "--test-endpoint", "http://127.0.0.1:1"])
    ok = p.returncode == 0 and os.path.exists(shot)
    detail: dict = {"rc": p.returncode}
    if ok:
        st = json.loads(p.stdout.decode("utf-8"))
        ub = st["ui_bounds"]
        chart_x, chart_y = ub["chart"][0], ub["chart"][1]
        plot_x, plot_y, plot_w, plot_h = _plot_rect_float(st)   # 浮点复刻（chart 本地）
        png = read_png(shot)
        w, h = png[0], png[1]
        # 独立换算：XOf/YOf（PNG 像素 == 客户区像素：截图即客户区尺寸；chart 本地
        # 坐标加 chart 原点即客户区坐标）
        vs, ve = _view_span(months, values, "all")
        vis = [(dstr, close) for dstr, close in _sz_rows()
               if _row_index_of_date(months, dstr) <= ve]
        y_min, y_max = _y_range(months, values, vs, ve, vis, k)

        def x_of(row):
            return plot_x + (row - vs) / (ve - vs) * plot_w

        def y_of(v):
            return (plot_y + plot_h) - (v - y_min) / (y_max - y_min) * plot_h

        # 按像素列分桶（与 exe 的 DecimateByPixel 同键：floor(浮点 x)——用浮点
        # 矩形计算，避免 dump 取整矩形把边界日期挪到邻列造成假偏差）
        cols = {}
        for dstr, close in vis:
            c = int(math.floor(x_of(_row_index_of_date(months, dstr))))
            cols.setdefault(c, []).append(close * k)
        checked = 0
        bad = []
        spans = []
        for c, vals in sorted(cols.items()):
            exp_span = abs(y_of(min(vals)) - y_of(max(vals)))
            if exp_span < 10.0:
                continue        # 小跨度列：线宽/抗锯齿占主导，无判别力
            checked += 1
            spans.append((c, round(exp_span, 1)))
            px_x = chart_x + c
            if px_x < 0 or px_x >= w:
                continue
            ys = [py for px, py in _find_series_px(
                png, (int(px_x), int(chart_y + plot_y), int(px_x) + 1,
                      int(chart_y + plot_y + plot_h)), "深证成指")]
            act_span = (max(ys) - min(ys)) if ys else 0.0
            if act_span < exp_span - 5.0:
                bad.append({"col": c, "expected_span": round(exp_span, 1),
                            "actual_span": round(act_span, 1), "n_px": len(ys)})
        detail.update({
            "png_size": [w, h], "y_min": round(y_min, 4), "y_max": round(y_max, 4),
            "columns_total": len(cols), "columns_checked": checked,
            "min_checked_columns": 30,
            "sample_expected_spans": spans[:12],
            "bad_columns": bad[:10], "bad_count": len(bad)})
        ok = checked >= 30 and not bad
    rep["index_envelope"] = detail | {"PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


# ---------------------------------------------------------------- 真实界面驱动（E1-24，§11.9）
# §11.9 用户实测（2026-12-07）：「缩放比例的下拉框点了切换，不会有效切换……下拉框
# 就是无效的」。根因在界面事件链路上：E1-17 全部经 --index-scale 命令行进入
#（ApplyOptions→SetIndexScale），测不到下拉框事件。本节用 ctypes Win32 消息按
# 真实点选/按键的消息顺序驱动 dist/观澜.exe 的真实窗口：
#   - ComboBox 原生类名 WindowsForms10.COMBOBOX.app.*（可编辑样式，焦点在 Edit
#     子控件上；「预设」是 DropDownList 样式、无 Edit 子控件——据此定位）；
#   - 鼠标点选：CB_SHOWDROPDOWN 打开列表，ComboLBox 上按系统真实点选顺序发
#     WM_MOUSEMOVE → WM_LBUTTONDOWN(MK_LBUTTON) → WM_LBUTTONUP；
#   - 键盘：WM_KEYDOWN/WM_KEYUP（F4 开列表、VK_UP/VK_DOWN 移动、VK_RETURN 提交）；
#   - 手输：逐字符 WM_KEYDOWN/WM_CHAR/WM_KEYUP 打进 Edit 子控件。
# 断言三件套：框内文字、数据目录 ui_settings.txt 字节、绘图区像素差
#（PrintWindow 截图前后比对）。
_U32 = ctypes.windll.user32
_K32 = ctypes.windll.kernel32
_G32 = ctypes.windll.gdi32
_WT = ctypes.wintypes


class _UiRect(ctypes.Structure):
    _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                ("right", ctypes.c_long), ("bottom", ctypes.c_long)]


def _ui_text(hwnd):
    n = _U32.SendMessageW(hwnd, 0x000E, 0, 0)          # WM_GETTEXTLENGTH
    buf = ctypes.create_unicode_buffer(n + 1)
    _U32.SendMessageW(hwnd, 0x000D, n + 1, buf)        # WM_GETTEXT
    return buf.value


def _ui_enum_children(hwnd):
    """(hwnd, 类名, 文字, 宽, 高) 列表（递归全部子孙）。"""
    out = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, _WT.HWND, _WT.LPARAM)
    def _cb(h, _lp):
        cls = ctypes.create_unicode_buffer(64)
        _U32.GetClassNameW(h, cls, 64)
        r = _UiRect()
        _U32.GetWindowRect(h, ctypes.byref(r))
        out.append((h, cls.value, _ui_text(h), r.right - r.left, r.bottom - r.top))
        return True

    _U32.EnumChildWindows(hwnd, _cb, 0)
    return out


def _ui_capture(hwnd):
    """PrintWindow 客户区截图 → (w, h, 32bpp BGRA 字节)；失败返回 None 数据。"""
    r = _UiRect()
    _U32.GetClientRect(hwnd, ctypes.byref(r))
    w, h = r.right, r.bottom
    if w <= 0 or h <= 0:
        return (0, 0, None)

    class _BIH(ctypes.Structure):
        _fields_ = [("biSize", ctypes.c_uint32), ("biWidth", ctypes.c_int32),
                    ("biHeight", ctypes.c_int32), ("biPlanes", ctypes.c_uint16),
                    ("biBitCount", ctypes.c_uint16), ("biCompression", ctypes.c_uint32),
                    ("biSizeImage", ctypes.c_uint32), ("biXPelsPerMeter", ctypes.c_int32),
                    ("biYPelsPerMeter", ctypes.c_int32), ("biClrUsed", ctypes.c_uint32),
                    ("biClrImportant", ctypes.c_uint32)]

    hdc_scr = _U32.GetDC(0)
    hdc = _G32.CreateCompatibleDC(hdc_scr)
    hbmp = _G32.CreateCompatibleBitmap(hdc_scr, w, h)
    _G32.SelectObject(hdc, hbmp)
    ok = _U32.PrintWindow(hwnd, hdc, 1 | 2)            # PW_CLIENTONLY | PW_RENDERFULLCONTENT
    bih = _BIH()
    bih.biSize = ctypes.sizeof(_BIH)
    bih.biWidth = w
    bih.biHeight = -h
    bih.biPlanes = 1
    bih.biBitCount = 32
    buf = ctypes.create_string_buffer(w * 4 * h)
    got = _G32.GetDIBits(hdc, hbmp, 0, h, buf, ctypes.byref(bih), 0)
    _U32.ReleaseDC(0, hdc_scr)
    _G32.DeleteObject(hbmp)
    _G32.DeleteDC(hdc)
    if not ok or got != h:
        return (w, h, None)
    return (w, h, buf.raw[: w * 4 * h])


def _ui_region_diff(cap1, cap2, region):
    """两幅截图在 region(x, y, w, h) 内的逐像素差异数（先按行比较加速）。"""
    w1, h1, b1 = cap1
    w2, h2, b2 = cap2
    if b1 is None or b2 is None or (w1, h1) != (w2, h2):
        return None
    x, y, rw, rh = region
    rowb = w1 * 4
    diff = 0
    for yy in range(y, min(y + rh, h1)):
        s = yy * rowb + x * 4
        e = s + rw * 4
        seg1, seg2 = b1[s:e], b2[s:e]
        if seg1 == seg2:
            continue
        for i in range(0, len(seg1), 4):
            if seg1[i:i + 4] != seg2[i:i + 4]:
                diff += 1
    return diff


def _ui_set_dpi_aware():
    """驱动进程设为 DPI 感知。观澜 exe 是 PerMonitorV2（本机 120dpi/125%）；DPI
    不感知的发送方，其鼠标消息坐标会被系统按 96→实际 DPI 缩放（实测 ×1.25），
    「点 1/100」实际落在「1/1000」（当前项）上——列表被当成点在原项关闭、
    什么都不变，复现不出真实点选。已设过/失败均无害（幂等）。"""
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            _U32.SetProcessDPIAware()
        except Exception:
            pass


class _UiScaleDriver:
    """dist/观澜.exe 真实窗口 + 缩放比例下拉框的消息驱动（E1-24 专用）。"""

    TITLE = "观澜 · 中美利率与 CPI + 深证成指"
    CB_SHOWDROPDOWN = 0x014F
    CB_GETDROPPEDSTATE = 0x0157
    CB_GETCURSEL = 0x0147
    LB_GETCURSEL = 0x0188
    LB_GETITEMRECT = 0x0198
    LB_GETTEXT = 0x0189
    LB_GETCOUNT = 0x018B
    QUICK = ["1/1", "1/10", "1/100", "1/1000", "1/10000"]

    def __init__(self, data_dir):
        _ui_set_dpi_aware()
        self.data_dir = data_dir
        self.p = subprocess.Popen(
            [EXE, "--data-dir", data_dir, "--test-endpoint", "http://127.0.0.1:1"],
            cwd=PROJ)
        self.hwnd = self._wait_window(20.0)
        if self.hwnd is None:
            raise RuntimeError("20 秒内未出现主窗口")
        # 启动后台自动检查（--test-endpoint 连 127.0.0.1:1 即拒）落定，免得状态行
        # 与刷新节奏进入截图比对（最多 20s，超时也继续）
        deadline = time.time() + 20.0
        while time.time() < deadline:
            kids = _ui_enum_children(self.hwnd)
            if not any("正在更新" in (t or "") for _h, _c, t, _w, _hh in kids):
                break
            time.sleep(0.5)
        kids = _ui_enum_children(self.hwnd)
        # 缩放比例下拉 = 带 Edit 子控件的可编辑组合框（「预设」是 DropDownList、
        # 无 Edit 子控件——据此区分两个组合框）
        self.combo = None
        for h, cls, t, _w, _hh in kids:
            if "COMBOBOX" not in cls.upper():
                continue
            if _U32.FindWindowExW(h, None, "Edit", None):
                self.combo = h
                break
        if self.combo is None:
            raise RuntimeError("找不到缩放比例下拉框（可编辑组合框）")
        self.edit = _U32.FindWindowExW(self.combo, None, "Edit", None)
        # 图表 = 面积最大的子控件（自定义 Control，约 1148×428）
        self.chart = max(kids, key=lambda c: c[3] * c[4])[0]
        time.sleep(0.5)

    # ---- 基础 ----
    def _wait_window(self, timeout):
        deadline = time.time() + timeout
        while time.time() < deadline:
            found = []

            @ctypes.WINFUNCTYPE(ctypes.c_bool, _WT.HWND, _WT.LPARAM)
            def _cb(h, _lp):
                if _U32.IsWindowVisible(h) and _ui_text(h) == self.TITLE:
                    found.append(h)
                return True

            _U32.EnumWindows(_cb, 0)
            for h in found:
                pid = _WT.DWORD()
                _U32.GetWindowThreadProcessId(h, ctypes.byref(pid))
                if pid.value == self.p.pid:
                    return h
            time.sleep(0.2)
        return None

    def snapshot(self):
        sp = os.path.join(self.data_dir, "ui_settings.txt")
        return {"combo_text": _ui_text(self.combo),
                "sel_index": _U32.SendMessageW(self.combo, self.CB_GETCURSEL, 0, 0),
                "dropped": _U32.SendMessageW(self.combo, self.CB_GETDROPPEDSTATE, 0, 0),
                "settings": open(sp, "rb").read() if os.path.exists(sp) else None}

    def capture(self):
        # 直接截图表子控件的客户区（对主窗 PrintWindow 实测会整体纵向偏移约
        # 64px——截到的“图表区”会混入按钮行的提示行文本，故截子控件本身）
        return _ui_capture(self.chart)

    def chart_diff(self, cap1, cap2):
        w, h = cap1[0], cap1[1]
        return _ui_region_diff(cap1, cap2, (0, 0, w, h))

    def stable_capture(self, timeout=4.0):
        """连续两次截图一致才返回（排除物理鼠标悬停等噪声；超时返回最后一幅）。"""
        cap = self.capture()
        deadline = time.time() + timeout
        while time.time() < deadline:
            time.sleep(0.25)
            cap2 = self.capture()
            if self.chart_diff(cap, cap2) == 0:
                return cap2
            cap = cap2
        return cap

    def hint_texts(self):
        return [t for _h, cls, t, _w, _hh in _ui_enum_children(self.hwnd)
                if "STATIC" in cls.upper() and t]

    def focus(self, hwnd):
        our = _K32.GetCurrentThreadId()
        fg = _U32.GetForegroundWindow()
        fg_tid = _U32.GetWindowThreadProcessId(fg, None) if fg else 0
        tgt_tid = _U32.GetWindowThreadProcessId(hwnd, None)
        att = []
        for tid in {fg_tid, tgt_tid}:
            if tid and tid != our and _U32.AttachThreadInput(our, tid, True):
                att.append(tid)
        try:
            _U32.SetForegroundWindow(self.hwnd)
            _U32.SetFocus(hwnd)
            ok = _U32.GetFocus() == hwnd
        finally:
            for tid in att:
                _U32.AttachThreadInput(our, tid, False)
        return ok

    def _key(self, hwnd, vk, char=False):
        _U32.SendMessageW(hwnd, 0x0100, vk, 0)          # WM_KEYDOWN
        if char:
            _U32.SendMessageW(hwnd, 0x0102, vk, 0)      # WM_CHAR
        _U32.SendMessageW(hwnd, 0x0101, vk, 0)          # WM_KEYUP

    def _find_listbox(self, timeout=3.0):
        deadline = time.time() + timeout
        while time.time() < deadline:
            found = []

            @ctypes.WINFUNCTYPE(ctypes.c_bool, _WT.HWND, _WT.LPARAM)
            def _cb(h, _lp):
                cls = ctypes.create_unicode_buffer(32)
                _U32.GetClassNameW(h, cls, 32)
                if cls.value == "ComboLBox" and _U32.IsWindowVisible(h):
                    found.append(h)
                return True

            _U32.EnumWindows(_cb, 0)
            if found:
                return found[0]
            time.sleep(0.05)
        return None

    # ---- 四条用户路径 ----
    def click_quick_item(self, item):
        """(a) 鼠标点选：打开列表后在 ComboLBox 上按真实点选消息顺序点该项。"""
        _U32.SendMessageW(self.combo, self.CB_SHOWDROPDOWN, 1, 0)
        time.sleep(0.3)
        lb = self._find_listbox()
        if not lb:
            return {"opened": False}
        n = _U32.SendMessageW(lb, self.LB_GETCOUNT, 0, 0)
        idx = None
        for i in range(n):
            buf = ctypes.create_unicode_buffer(64)
            _U32.SendMessageW(lb, self.LB_GETTEXT, i, buf)
            if buf.value == item:
                idx = i
                break
        if idx is None:
            _U32.SendMessageW(self.combo, self.CB_SHOWDROPDOWN, 0, 0)
            return {"opened": True, "item_found": False}
        rc = _UiRect()
        _U32.SendMessageW(lb, self.LB_GETITEMRECT, idx, ctypes.byref(rc))
        lp = ((rc.top + rc.bottom) // 2) * 0x10000 + ((rc.left + rc.right) // 2)
        _U32.SendMessageW(lb, 0x0200, 0, lp)            # WM_MOUSEMOVE
        _U32.SendMessageW(lb, 0x0201, 1, lp)            # WM_LBUTTONDOWN（MK_LBUTTON）
        _U32.SendMessageW(lb, 0x0202, 0, lp)            # WM_LBUTTONUP
        time.sleep(0.4)
        return {"opened": True, "item_found": True, "index": idx}

    def keyboard_select(self, item):
        """(b) 键盘：F4 点开列表 → 方向键移动（取更近方向，编辑框文字随每步更新）
        → 回车。回车打给 ComboLBox：展开的列表持有提交状态，这是原生组合框
        「回车=提交并收起」的处理位置（打给 Edit 实测不会触发原生提交）。"""
        self.focus(self.combo)
        self._key(self.combo, 0x73)                     # F4：开列表
        time.sleep(0.3)
        cur = _U32.SendMessageW(self.combo, self.CB_GETCURSEL, 0, 0)
        want = self.QUICK.index(item)
        ups = (cur - want) % len(self.QUICK)
        downs = (want - cur) % len(self.QUICK)
        vk = 0x26 if ups <= downs else 0x28
        for _ in range(min(ups, downs)):
            self._key(self.combo, vk)
            time.sleep(0.1)
        lb = self._find_listbox()
        if lb:
            self._key(lb, 0x0D)                         # VK_RETURN → 原生提交并收起
        else:
            self._key(self.edit, 0x0D)
        time.sleep(0.4)
        return {"steps": min(ups, downs), "vk": hex(vk), "enter_to": "listbox" if lb else "edit"}

    def type_and_enter(self, text):
        """(c) 手输一个值后回车。"""
        typed = self._type_text(text)
        self._key(self.edit, 0x0D)                      # VK_RETURN
        time.sleep(0.4)
        return {"typed": typed}

    def type_and_tab(self, text):
        """(d) 手输一个值后 Tab 切走焦点（触发 Validated）。"""
        typed = self._type_text(text)
        self._key(self.edit, 0x09)                      # VK_TAB
        time.sleep(0.4)
        return {"typed": typed}

    def _type_text(self, text):
        """逐字符 WM_KEYDOWN/WM_CHAR/WM_KEYUP 打进 Edit。清空现有内容用
        EM_SETSEL 全选 + 退格（真实用户的「选中替换」；裸退格在 SetIndexScale
        回显后的光标状态下实测偶发删不动，兜底再逐字符退格）。"""
        self.focus(self.edit)
        _U32.SendMessageW(self.edit, 0x00B1, 0, -1)      # EM_SETSEL 全选
        self._key(self.edit, 0x08, char=True)           # VK_BACK 删除选区
        for _ in range(24):
            cur = _ui_text(self.edit)
            if not cur:
                break
            self._key(self.edit, 0x08, char=True)
        for ch in text:
            self._key(self.edit, ord(ch), char=True)
        return _ui_text(self.edit)

    def close(self):
        _U32.PostMessageW(self.hwnd, 0x0010, 0, 0)      # WM_CLOSE
        try:
            self.p.wait(timeout=8)
        except subprocess.TimeoutExpired:
            self.p.kill()
            self.p.wait()
        return self.p.returncode


def step_index_scale_ui(rep):
    """E1-24（§11.9 用户实测反馈）：缩放比例下拉框走**真实界面控件路径**——
    启动真实窗口，Win32 消息按真实点选/按键顺序驱动四条用户路径：
    (a) 鼠标点开下拉、点选一项；(b) 键盘：点开后方向键移动、回车；
    (c) 手输一个值后回车；(d) 手输一个值后 Tab 切走焦点。
    每条路径断言三件事：框内文字（规范化文案）、ui_settings.txt 写出/保持的
    字节、图表绘图区像素变化（非法输入则断言不变）。另断言：越界夹紧（输 2 →
    1/1）、非法输入回退上一个有效值且非模态提示行说明、重启（真实窗口）恢复
    记住的值。覆盖 1.2.0.0「点了切换无效」的缺陷面（SelectionChangeCommitted
    时 Text 仍是旧值）——E1-17 的命令行路径测不到，E1-21 变异⑥证明变红。"""
    per = {}
    ok = True
    d = mkdata()
    drv = None
    try:
        try:
            drv = _UiScaleDriver(d)
        except Exception as e:
            rep["index_scale_ui"] = {"launch_error": repr(e), "PASS": False}
            return False
        assert drv is not None
        base = drv.snapshot()
        per["baseline"] = base
        ok = ok and base["combo_text"] == "1/1000" and base["settings"] is None

        def run(name, drive, want_text, want_settings, want_sel=None,
                 want_change=True):
            nonlocal ok
            before = drv.snapshot()
            cap1 = drv.stable_capture()
            info = drive()
            cap2 = drv.stable_capture()
            after = drv.snapshot()
            diff = drv.chart_diff(cap1, cap2)
            case = {"before": before["combo_text"], "info": info, "after": after,
                    "chart_pixel_diff": diff,
                    "want": {"text": want_text, "settings": want_settings,
                             "sel": want_sel, "change": want_change}}
            c_ok = after["combo_text"] == want_text and diff is not None \
                and (diff > 2000 if want_change else diff <= 2000)
            if want_settings is not None:
                c_ok = c_ok and after["settings"] == want_settings
            else:
                c_ok = c_ok and after["settings"] == before["settings"]
            if want_sel is not None:
                c_ok = c_ok and after["sel_index"] == want_sel
            case["PASS"] = bool(c_ok)
            per[name] = case
            ok = ok and c_ok
            return case

        run("a_mouse_click_1_100", lambda: drv.click_quick_item("1/100"),
            "1/100", b"index_scale=1/100\r\n", want_sel=2)
        run("b_keyboard_1_10", lambda: drv.keyboard_select("1/10"),
            "1/10", b"index_scale=1/10\r\n")
        run("c_type_1_250_enter", lambda: drv.type_and_enter("1/250"),
            "1/250", b"index_scale=1/250\r\n")
        run("c2_type_2_clamped", lambda: drv.type_and_enter("2"),
            "1/1", b"index_scale=1/1\r\n")
        run("d_type_0_0004_tab", lambda: drv.type_and_tab("0.0004"),
            "1/2500", b"index_scale=1/2500\r\n")
        run("e_type_abc_invalid", lambda: drv.type_and_enter("abc"),
            "1/2500", None, want_change=False)
        # 非法输入的非模态提示行（按钮行左侧，平时为空）
        hints = [t for t in drv.hint_texts() if "无法识别" in t]
        per["invalid_hint"] = hints
        ok = ok and len(hints) == 1 and "abc" in hints[0]
        # 记住设置：同一数据目录重新启动真实窗口 → 恢复 1/2500
        drv.close()
        drv = _UiScaleDriver(d)
        snap = drv.snapshot()
        per["restart_ui"] = {"combo_text": snap["combo_text"],
                             "settings": snap["settings"]}
        ok = ok and snap["combo_text"] == "1/2500" \
            and snap["settings"] == b"index_scale=1/2500\r\n"
    finally:
        if drv is not None:
            drv.close()
        shutil.rmtree(d, ignore_errors=True)
    rep["index_scale_ui"] = per | {"PASS": ok}
    return ok


# ---------------------------------------------------------------- 变异（E1-21）
_MUTATIONS = [
    {
        "name": "mut1_no_index_line",
        "desc": "注释掉指数画线调用（ChartControl.DrawIndexSeries(g, dpi)）",
        "edits": [("app/ChartControl.cs",
                   "            DrawIndexSeries(g, dpi);",
                   "            // DrawIndexSeries(g, dpi);   // 变异①：不画指数曲线")],
        "expect_red": ["index_pixels", "index_envelope"],
    },
    {
        "name": "mut2_no_clamp",
        "desc": "去掉越界夹紧（ScaleUtil.Clamp 直接原样返回）",
        "edits": [("app/UiUtil.cs",
                   "        public static double Clamp(double k)\n"
                   "        {\n"
                   "            if (double.IsNaN(k)) return Default;\n"
                   "            if (k < Min) return Min;\n"
                   "            if (k > Max) return Max;\n"
                   "            return k;\n"
                   "        }",
                   "        public static double Clamp(double k)\n"
                   "        {\n"
                   "            return k;   // 变异②：不夹紧\n"
                   "        }")],
        "expect_red": ["index_scale"],
    },
    {
        "name": "mut3_default_1_100",
        "desc": "默认倍率改成 1/100（ScaleUtil.Default）",
        "edits": [("app/UiUtil.cs",
                   "        public const double Default = 1.0 / 1000.0;",
                   "        public const double Default = 1.0 / 100.0;   // 变异③：默认倍率改 1/100")],
        "expect_red": ["index_scale", "index_scale_ui"],
    },
    {
        # M2（§11.7 独审遗留）变异④：横坐标整体偏移一天——上批的像素断言盒子取自
        # dump 的 queried 像素（与绘制共用同一套换算），自我一致查不出；新的
        # index_xformula 步骤用独立公式从数据文件算期望值，窄窗下偏移 ~5px 必变红
        "name": "mut4_rowindex_d",
        "desc": "RowIndexOfDate 的 (d-1) 改成 d（横坐标系统性偏移）",
        "edits": [("app/ChartControl.cs",
                   "            return rowStart + (double)(d - 1) / (double)dim;",
                   "            return rowStart + (double)(d) / (double)dim;   // 变异④：横坐标偏移一天")],
        "expect_red": ["index_xformula"],
    },
    {
        # M2 变异⑤：抽稀丢包络——每列只留第一个点，纵向跨度塌缩到线宽；新的
        # index_envelope 步骤逐列比对期望跨度，必变红
        "name": "mut5_decimate_first_only",
        "desc": "抽稀改成每列只保留第一个点（丢纵向包络）",
        "edits": [("app/ChartControl.cs",
                   "        private static void FlushBucket(List<PointF> outPts, PointF first, PointF minP,\n"
                   "            PointF maxP, PointF last, bool minFirst)\n"
                   "        {\n"
                   "            AppendPt(outPts, first);\n"
                   "            if (minFirst) { AppendPt(outPts, minP); AppendPt(outPts, maxP); }\n"
                   "            else { AppendPt(outPts, maxP); AppendPt(outPts, minP); }\n"
                   "            AppendPt(outPts, last);\n"
                   "        }",
                   "        private static void FlushBucket(List<PointF> outPts, PointF first, PointF minP,\n"
                   "            PointF maxP, PointF last, bool minFirst)\n"
                   "        {\n"
                   "            AppendPt(outPts, first);   // 变异⑤：每列只留第一个点（丢包络）\n"
                   "        }")],
        "expect_red": ["index_envelope"],
    },
    {
        # §11.9 变异⑥：撤销「下拉点选提交读提交项」的修复——SelectionChangeCommitted
        # 退回读编辑框旧文本（1.2.0.0 用户实测「下拉点选无效」的根因复刻）。新的
        # index_scale_ui 步骤经真实界面控件路径，鼠标点选用例必红；E1-17 命令行
        # 路径测不到、仍绿——正好证明该步骤测的是界面链路。
        "name": "mut6_scale_ui_stale_text",
        "desc": "下拉点选提交读回旧文本（撤销 §11.9 修复：SelectionChangeCommitted 不读提交项）",
        "edits": [("app/MainForm.cs",
                   "ApplyScaleFromUi(true); };",
                   "ApplyScaleFromUi(false); };   // 变异⑥：点选提交读旧文本")],
        "expect_red": ["index_scale_ui"],
    },
]

_MUTATION_STEPS = ["index_builtin", "index_scale", "index_card_hover", "index_pixels",
                   "index_xformula", "index_envelope", "index_scale_ui"]


def _run_selftest_subset():
    """跑 index 步骤子集（子进程，--only），返回 {step: PASS} 与退出码。"""
    cmd = [sys.executable, os.path.abspath(__file__), "--only", ",".join(_MUTATION_STEPS)]
    p = subprocess.run(cmd, capture_output=True, cwd=PROJ, timeout=900)
    summary = {}
    try:
        out = p.stdout.decode("utf-8", "replace")
        data = json.loads(out[out.find("{"):])
        for k, v in data.get("steps", {}).items():
            summary[k] = bool(v.get("PASS"))
    except Exception as e:
        summary = {"parse_error": repr(e), "stdout_tail": p.stdout.decode("utf-8", "replace")[-400:],
                   "stderr_tail": p.stderr.decode("utf-8", "replace")[-400:]}
    return summary, p.returncode


def _rebuild_dist():
    p = subprocess.run([sys.executable, os.path.join(PROJ, "scripts", "build_exe.py")],
                       capture_output=True, cwd=PROJ, timeout=300)
    return p.returncode == 0, p.stdout.decode("utf-8", "replace")[-200:]


def step_mutations(rep):
    """E1-21（§11 变异）：逐个注入缺陷 → 重建 dist → 跑 E1-16..E1-19 子集 →
    还原源码 → 重建。每条变异断言：恰好预期步骤变红（其余步骤仍绿）、源码
    还原后与原内容逐字节一致、还原重建后子集全绿。"""
    results = {}
    ok_all = True
    for mut in _MUTATIONS:
        detail = {"desc": mut["desc"]}
        originals = {}
        try:
            for path, old, new in mut["edits"]:
                full = os.path.join(PROJ, path)
                with open(full, encoding="utf-8") as f:
                    src = f.read()
                if src.count(old) != 1:
                    raise RuntimeError("变异锚点不是唯一匹配: %s (%d 处)" % (path, src.count(old)))
                originals[full] = src
                with open(full, "w", encoding="utf-8", newline="") as f:
                    f.write(src.replace(old, new))
            built, build_log = _rebuild_dist()
            detail["rebuilt"] = built
            if not built:
                raise RuntimeError("变异构建失败: " + build_log)
            summary, rc = _run_selftest_subset()
            red = sorted(k for k, v in summary.items() if k in _MUTATION_STEPS and v is False)
            detail["subset"] = summary
            detail["rc"] = rc
            detail["red_steps"] = red
            detail["expected_red"] = sorted(mut["expect_red"])
            ok = red == sorted(mut["expect_red"]) and all(
                summary.get(k) is True for k in _MUTATION_STEPS if k not in mut["expect_red"])
            detail["only_expected_red_others_green"] = ok
            ok_all = ok_all and ok
        finally:
            # 还原源码（逐字节）并重建干净 dist
            restored = True
            for full, src in originals.items():
                with open(full, "w", encoding="utf-8", newline="") as f:
                    f.write(src)
                with open(full, encoding="utf-8") as f:
                    restored = restored and f.read() == src
            rebuilt, _log = _rebuild_dist()
            detail["source_restored"] = restored
            detail["dist_rebuilt_clean"] = rebuilt
            ok_all = ok_all and restored and rebuilt
        results[mut["name"]] = detail
    # 还原后全绿（子集再跑一遍，作为「还原后全绿」的机器证据）
    summary, rc = _run_selftest_subset()
    results["after_restore_all_green"] = {"subset": summary, "rc": rc,
                                          "PASS": rc == 0 and all(summary.get(k) for k in _MUTATION_STEPS)}
    ok_all = ok_all and results["after_restore_all_green"]["PASS"]
    rep["mutations"] = results
    rep["mutations"]["PASS"] = ok_all
    return ok_all


# ---------------------------------------------------------------- 几何断言
def step_geometry(rep, st):
    ub = st["ui_bounds"]
    cw, ch = st["client_size"]
    inside = {}
    for k, r in ub.items():
        x, y, w, h = r
        ok_r = x >= 0 and y >= 0 and x + w <= cw + 2 and y + h <= ch + 2
        inside[k] = ok_r
    all_inside = all(inside.values())

    def parent_of(k):
        if k.startswith("card") and "_" in k:
            return k.split("_")[0]
        if k == "plot":
            return "chart"
        if k == "foot3_text":
            return "foot3"      # §11 A9：脚注文字 ⊂ 脚注矩形（实测文字宽度另有限宽断言）
        return None

    overlaps = []
    keys = list(ub.keys())
    for i in range(len(keys)):
        for j in range(i + 1, len(keys)):
            a, b = keys[i], keys[j]
            ra, rb = ub[a], ub[b]
            ax1, ay1, ax2, ay2 = ra[0], ra[1], ra[0] + ra[2], ra[1] + ra[3]
            bx1, by1, bx2, by2 = rb[0], rb[1], rb[0] + rb[2], rb[1] + rb[3]
            ix = max(0, min(ax2, bx2) - max(ax1, bx1))
            iy = max(0, min(ay2, by2) - max(ay1, by1))
            if ix > 2 and iy > 2:
                # 允许：卡片内文字 ⊂ 卡片；plot ⊂ chart
                pa, pb = parent_of(a), parent_of(b)
                if pa == b or pb == a:
                    continue
                overlaps.append((a, b, ix, iy))
    cards_ok = True
    # M4（§11.7 独审遗留）：读数卡两两不相交的循环由 4 张改为 5 张（第五张「深证成指」
    # 同入判定；pairwise 部分本就全量，此处补齐专用循环）
    card_rects = [tuple(ub["card%d" % i]) for i in range(5)]
    for i in range(5):
        x, y, w, h = card_rects[i]
        if x < 0 or y < 0 or x + w > cw or y + h > ch:
            cards_ok = False
    for i in range(5):
        for j in range(i + 1, 5):
            a, b = card_rects[i], card_rects[j]
            if a[0] + a[2] > b[0] + 2 or b[0] + b[2] > a[0] + 2:
                pass  # 横向排列，仅判 x 方向重叠
            if min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]) > 2:
                cards_ok = False
    # §11 A9：脚注第三行加「数据截至某日（来源）」后缀后，文字实测宽度须在脚注矩形内
    # （当前窗口），折算 96dpi 后须在最小窗口 1100×640 的脚注矩形宽（(1100−32)=1068px）
    # 内——文字宽度随 DPI 线性缩放，一处折算即覆盖各 DPI 的最小窗口情形
    foot3_text_ok = False
    if "foot3_text" in ub and "foot3" in ub:
        text_w = ub["foot3_text"][2]
        label_w = ub["foot3"][2]
        w96 = text_w * 96.0 / st["dpi"]
        foot3_text_ok = (text_w <= label_w - 4) and (w96 <= 1068 - 18)
    ok = all_inside and not overlaps and cards_ok and foot3_text_ok
    rep["geometry"] = {
        "client": st["client_size"],
        "outside_client": [k for k, v in inside.items() if not v],
        "overlaps": overlaps,
        "cards_disjoint_and_inside": cards_ok,
        "cards_checked": 5,
        "foot3_text": {"rect": ub.get("foot3_text"), "label_rect": ub.get("foot3"),
                       "width_at_96dpi": round(ub.get("foot3_text", [0, 0, 0, 0])[2] * 96.0 / st["dpi"], 1),
                       "fits_label_and_min_window": foot3_text_ok},
        "note": "无法用视觉工具看图（vision 工具在本会话不可用），"
                "以 exe 输出的 GDI 实测矩形做重叠/越界断言 + PNG 像素计数",
        "PASS": ok,
    }
    return ok


def step_screenshots(rep):
    os.makedirs(SHOTS, exist_ok=True)
    d = mkdata()
    shots = [
        ("01_全跨度.png", ["--view", "all"]),
        ("02_近10年.png", ["--view", "10y"]),
        ("03_近1年.png", ["--view", "1y"]),
        ("04_悬停.png", ["--view", "10y", "--hover", "2024-06"]),
        ("05_隐藏一条曲线.png", ["--view", "10y", "--hidden", "中国CPI同比"]),
    ]
    st_ref = dump([], d)
    chart_rect = None
    ch = st_ref["ui_bounds"].get("chart")
    if ch:
        chart_rect = (ch[0], ch[1], ch[0] + ch[2], ch[1] + ch[3])
    per = {}
    ok_all = True
    for name, args in shots:
        path = os.path.join(SHOTS, name)
        p = run(["--data-dir", d, "--screenshot", path] + args)
        ok = p.returncode == 0 and os.path.exists(path)
        if ok:
            png = read_png(path)
            w, h = png[0], png[1]
            ok = (w, h) == tuple(st_ref["client_size"])
            # 曲线像素只在图表区域内统计（读数卡标题/复选框文字也用系列色，
            # 但它们在图表矩形之外，不参与曲线断言）
            counts = {k: count_color(png, rgb, chart_rect) for k, rgb in SERIES_RGB.items()}
            hidden = []
            if "--hidden" in args:
                hi = args.index("--hidden")
                hidden = [n.strip() for n in args[hi + 1].split(",") if n.strip()]
            visible_ok = all(counts[k] >= 400 for k in SERIES if k not in hidden)
            hidden_ok = all(counts[k] <= 20 for k in hidden)
            ok = ok and visible_ok and hidden_ok
            per[name] = {"size": [w, h], "chart_color_px": counts, "hidden": hidden,
                         "visible_ok": visible_ok, "hidden_ok": hidden_ok}
        else:
            per[name] = {"rc": p.returncode, "missing": True}
        ok_all = ok_all and ok
    rep["screenshots"] = {"dir": SHOTS, "dpi": st_ref["dpi"], "shots": per, "PASS": ok_all}
    shutil.rmtree(d, ignore_errors=True)
    return ok_all, st_ref


def step_run_all(rep):
    sha_before = sha256_file(WORKBOOK)
    cmd = None
    if shutil.which("uv"):
        cmd = ["uv", "run", "--with", "openpyxl", "--with", "pywin32",
               "--with", "pillow", "python", os.path.join(HERE, "run_all.py")]
    else:
        cmd = [sys.executable, os.path.join(HERE, "run_all.py")]
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    p = subprocess.run(cmd, capture_output=True, cwd=PROJ, timeout=900, env=env)
    passed = None
    summary = None
    try:
        out = p.stdout.decode("utf-8", "replace")
        summary = json.loads(out[out.find("{"):])
        passed = bool(summary.get("PASS"))
    except Exception:
        summary = {"stdout_tail": p.stdout.decode("utf-8", "replace")[-400:],
                   "stderr_tail": p.stderr.decode("utf-8", "replace")[-400:]}
    sha_after = sha256_file(WORKBOOK)
    ok = p.returncode == 0 and passed and sha_before == sha_after
    rep["run_all_and_workbook"] = {
        "cmd": " ".join(os.path.basename(c) for c in cmd[:2]),
        "rc": p.returncode,
        "stages": (summary or {}).get("stages"),
        "workbook_sha_before": sha_before,
        "workbook_sha_after": sha_after,
        "sha_unchanged": sha_before == sha_after,
        "sha_note": "只断言运行前后不变（不写死入库哈希——工作簿重建/另存后自动跟随，独审 M-9）",
        "PASS": ok,
    }
    return ok


# ---------------------------------------------------------------- 主入口
def _parse_cli_args():
    """--only a,b,c（只跑指定步骤，变异子集用）；--skip-mutations（跳过 E1-21）。"""
    only = None
    skip_mutations = False
    args = sys.argv[1:]
    i = 0
    while i < len(args):
        a = args[i]
        if a == "--only":
            if i + 1 >= len(args):
                sys.exit("--only 需要逗号分隔的步骤名")
            only = set(x.strip() for x in args[i + 1].split(",") if x.strip())
            i += 2
        elif a == "--skip-mutations":
            skip_mutations = True
            i += 1
        else:
            sys.exit("未知参数: %s（可用: --only <步骤,..> / --skip-mutations）" % a)
    return only, skip_mutations


def main() -> int:
    only, skip_mutations = _parse_cli_args()
    rep = {"exe": EXE, "exe_sha256": sha256_file(EXE), "steps": {}}
    results = []

    def want(name):
        return only is None or name in only

    # 需要 data/raw 展开口径的步骤（only 子集不含时跳过加载，加快变异子集）
    need_exp = want("builtin_vs_csv") or want("builtin_vs_workbook") \
        or want("windows") or want("custom_defaults")
    exp = exp_months = None
    if need_exp:
        step_ok, exp, exp_months = step_builtin_vs_csv(rep["steps"])
        if want("builtin_vs_csv"):
            results.append(("builtin_vs_csv", step_ok))

    if want("builtin_vs_workbook"):
        results.append(("builtin_vs_workbook", step_builtin_vs_workbook(rep["steps"], exp, exp_months)))
    if want("add_delete"):
        results.append(("add_delete", step_add_delete(rep["steps"])))
    if want("hidden"):
        results.append(("hidden", step_hidden(rep["steps"])))
    if want("windows"):
        results.append(("windows", step_windows(rep["steps"], exp, exp_months)))
    if want("custom_defaults"):
        results.append(("custom_defaults", step_custom_defaults(rep["steps"], exp, exp_months)))
    if want("assemblies"):
        results.append(("assemblies", step_assemblies(rep["steps"])))
    if want("no_pollution"):
        results.append(("no_pollution", step_no_pollution(rep["steps"])))
    if want("rebuild"):
        results.append(("rebuild", step_rebuild(rep["steps"])))
    if want("rename"):
        results.append(("rename", step_rename(rep["steps"])))
    if want("version"):
        results.append(("version", step_version(rep["steps"])))
    if want("icon"):
        results.append(("icon", step_icon(rep["steps"])))
    if want("form_icon"):
        results.append(("form_icon", step_form_icon(rep["steps"])))

    # §11 深证成指（E1-16..E1-19）
    if want("index_builtin"):
        results.append(("index_builtin", step_index_builtin(rep["steps"])))
    if want("index_scale"):
        results.append(("index_scale", step_index_scale(rep["steps"])))
    if want("index_card_hover"):
        results.append(("index_card_hover", step_index_card_hover(rep["steps"])))
    if want("index_pixels"):
        results.append(("index_pixels", step_index_pixels(rep["steps"])))
    # M2（§11.7 独审遗留）：横坐标独立公式断言 + 抽稀纵向包络断言
    if want("index_xformula"):
        results.append(("index_xformula", step_index_xformula(rep["steps"])))
    if want("index_envelope"):
        results.append(("index_envelope", step_index_envelope(rep["steps"])))
    # §11.9：缩放比例下拉框走真实界面控件路径（用户实测缺陷的回归测试）
    if want("index_scale_ui"):
        results.append(("index_scale_ui", step_index_scale_ui(rep["steps"])))

    shot_ok, st_ref = True, None
    if want("screenshots"):
        shot_ok, st_ref = step_screenshots(rep["steps"])
        results.append(("screenshots", shot_ok))
    # 注意不能用 `ok = ok and step(...)`（短路会让后续步骤不执行）
    if want("geometry"):
        if st_ref is None:
            d = mkdata()
            st_ref = dump([], d)
            shutil.rmtree(d, ignore_errors=True)
        results.append(("geometry", step_geometry(rep["steps"], st_ref)))
    if want("run_all_and_workbook"):
        results.append(("run_all_and_workbook", step_run_all(rep["steps"])))

    # 变异（E1-21）最后跑：逐个 注入→重建→子集→还原→重建，全程机器取证
    if want("mutations") and not skip_mutations and only is None:
        results.append(("mutations", step_mutations(rep["steps"])))

    ok = all(v for _k, v in results)
    rep["PASS"] = ok
    print(json.dumps(rep, ensure_ascii=False, indent=1, default=str))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
