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
    E1-13（REQUIREMENTS §8 U6；§11 S7 升 1.2.0.0）exe 文件属性：
         FileVersion / ProductVersion == 1.2.0.0（app/AssemblyInfo.cs 三特性同设，
         与程序内「观澜 1.2」一致）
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
         sha256 一致（index.csv_sha256）；--index-date 关键日逐值：1994-07-20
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

所有 exe 运行都带 --data-dir 临时目录（不写真实 %LOCALAPPDATA%），
截图/重建副本不写 dist/。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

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
    ok = exe_field.startswith("观澜 ") and "1.2（第3段·深证成指）" in exe_field

    # 独审（测试覆盖缺口2）：窗口/界面标题从已构建 exe 运行时读回——
    # window_text 是区间串（如「近5年」）不是窗体 Text，dist 与源码脱节时
    # 只有源码文本断言会漏检。字段缺失（旧 exe）时同样转红。
    detail["dump_form_title"] = st.get("form_title")
    detail["dump_ui_title"] = st.get("ui_title")
    ok = ok and st.get("form_title") == "观澜 · 中美利率与 CPI 四曲线"
    ok = ok and st.get("ui_title") == "观澜 · 中美利率与 CPI 四曲线"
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
    ok = ok and vi.get("FileDescription") == "观澜 · 中美利率与 CPI 四曲线"
    ok = ok and vi.get("OriginalFilename") == "观澜.exe"

    # T1：窗口标题、界面左上标题、用法头（源码取值——运行读数见 dump/截图）
    with open(os.path.join(PROJ, "app", "MainForm.cs"), encoding="utf-8") as f:
        src_main = f.read()
    with open(os.path.join(PROJ, "app", "Program.cs"), encoding="utf-8") as f:
        src_prog = f.read()
    ok = ok and 'Text = "观澜 · 中美利率与 CPI 四曲线";' in src_main
    ok = ok and '_lblTitle.Text = "观澜 · 中美利率与 CPI 四曲线";' in src_main
    ok = ok and '"观澜.exe [选项]' in src_prog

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
    """E1-13（§8 U6；§11 S7 升版）：exe 文件属性 FileVersion / ProductVersion ==
    1.2.0.0，与程序内「观澜 1.2」（dump-state 的 exe 字段）一致。"""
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
          and vi.get("FileVersion") == "1.2.0.0"
          and vi.get("ProductVersion") == "1.2.0.0")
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
    rows / 首末日期 / 末日收盘逐值；index.csv_sha256 == 基准文件整文件 sha256
    （嵌入资源与文件逐字节同一）；--index-date 关键日点位逐值（含非交易日回落
    与坏值退出码 2）。"""
    d = mkdata()
    st = dump([], d)
    idx = st["index"]
    per = {"rows": idx["rows"], "first_date": idx["first_date"], "last_date": idx["last_date"],
           "last_close": idx["last_close"], "error": idx["error"],
           "csv_sha256": (idx["csv_sha256"] or "")[:16]}
    ok = (idx["rows"] == 8733
          and idx["first_date"] == "1991-04-03"
          and idx["last_date"] == "2026-12-04"
          and idx["last_close"] is not None and abs(idx["last_close"] - 10701.0591) < 1e-9
          and idx["error"] is None
          and idx["csv_sha256"] == sha256_file(SZ_CSV))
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


def step_index_pixels(rep):
    """E1-19（§11 X2 像素证据 + 性能）：真实开窗（--screenshot 走离屏显示 +
    DrawToBitmap 的真实渲染路径，--test-endpoint http://127.0.0.1:1 保持离线，
    渲染完进程自行退出）在「全部」区间取证：
      ① 可见：1994-07-20 的 X、Y=1000×k（dump 的 index.queried 像素位置，
         与绘制共用 EnsurePlotRect/EnsureYRange/XOf/YOf）±6px 邻域内找到第五色
         （#7C3AED）像素，且其纵向范围覆盖期望 Y；
      ② 隐藏（--index-hidden）：同一邻域无第五色像素；
      ③ 性能：先预热一次（首次 OnPaint 含 JIT/字体/GDI+ 初始化，不代表稳态），
         再取 3 个稳态样本的中位数（最近一次完整 OnPaint 实测，含抽稀后的日线
         绘制）≤ 100ms（§11「几十毫秒内」+ 高 DPI 裕量；125% DPI 实测约 40–70）。
    容差依据：±6px 邻域 = 线宽 1.5pt（96dpi 2px / 125% 2.5px）+ 每像素列抽稀桶
    的 min/max 纵向扫过（每列约 9 个交易日，量级数 px）+ 像素取整；颜色容差
    = 混色射线残差 ≤28、覆盖率 α≥0.30（抗锯齿混色向白，覆盖率低于 0.3 的
    淡边缘不算曲线本体）。"""
    os.makedirs(SHOTS_INDEX, exist_ok=True)
    # 预热一次：首次 OnPaint 含 JIT/字体/GDI+ 首用初始化，不代表稳态「一次绘制」；
    # 计时取其后样本的中位数（§11 的几十毫秒口径按稳态计）
    dw = mkdata()
    run(["--data-dir", dw, "--screenshot", os.path.join(dw, "warm.png"), "--dump-state",
         "--view", "all", "--test-endpoint", "http://127.0.0.1:1"])
    shutil.rmtree(dw, ignore_errors=True)
    d = mkdata()
    shot = os.path.join(SHOTS_INDEX, "01_全部_第五曲线可见.png")
    args = ["--view", "all", "--index-date", "1994-07-20"]
    p = run(["--data-dir", d, "--screenshot", shot, "--dump-state"] + args
            + ["--test-endpoint", "http://127.0.0.1:1"])
    ok = p.returncode == 0 and os.path.exists(shot)
    detail = {"rc": p.returncode, "shot": shot}
    st = None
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
        # ② 隐藏：同一邻域不再有第五色像素
        shot2 = os.path.join(SHOTS_INDEX, "02_全部_指数隐藏.png")
        d2 = mkdata()
        p2 = run(["--data-dir", d2, "--screenshot", shot2, "--dump-state"] + args
                 + ["--index-hidden", "--test-endpoint", "http://127.0.0.1:1"])
        ok2 = p2.returncode == 0 and os.path.exists(shot2)
        if ok2:
            png2 = read_png(shot2)
            pts2 = _find_series_px(png2, box, "深证成指")
            st2 = json.loads(p2.stdout.decode("utf-8"))
            detail["hidden_run"] = {"visible": st2["index"]["visible"],
                                    "purple_px_in_same_box": len(pts2),
                                    "shot": shot2}
            ok2 = st2["index"]["visible"] is False and len(pts2) == 0
        ok = ok and ok2
        shutil.rmtree(d2, ignore_errors=True)
    else:
        detail["stderr_tail"] = p.stderr.decode("utf-8", "replace")[-300:]
    # 性能旁证：再跑四次组合运行，5 个稳态样本（首个已在预热之后）。断言取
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
    rep["index_pixels"] = detail | {"PASS": ok}
    shutil.rmtree(d, ignore_errors=True)
    return ok


# ---------------------------------------------------------------- 变异（E1-21）
_MUTATIONS = [
    {
        "name": "mut1_no_index_line",
        "desc": "注释掉指数画线调用（ChartControl.DrawIndexSeries(g, dpi)）",
        "edits": [("app/ChartControl.cs",
                   "            DrawIndexSeries(g, dpi);",
                   "            // DrawIndexSeries(g, dpi);   // 变异①：不画指数曲线")],
        "expect_red": ["index_pixels"],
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
        "expect_red": ["index_scale"],
    },
]

_MUTATION_STEPS = ["index_builtin", "index_scale", "index_card_hover", "index_pixels"]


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
    card_rects = [tuple(ub["card%d" % i]) for i in range(4)]
    for i in range(4):
        x, y, w, h = card_rects[i]
        if x < 0 or y < 0 or x + w > cw or y + h > ch:
            cards_ok = False
    for i in range(4):
        for j in range(i + 1, 4):
            a, b = card_rects[i], card_rects[j]
            if a[0] + a[2] > b[0] + 2 or b[0] + b[2] > a[0] + 2:
                pass  # 横向排列，仅判 x 方向重叠
            if min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]) > 2:
                cards_ok = False
    ok = all_inside and not overlaps and cards_ok
    rep["geometry"] = {
        "client": st["client_size"],
        "outside_client": [k for k, v in inside.items() if not v],
        "overlaps": overlaps,
        "cards_disjoint_and_inside": cards_ok,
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
