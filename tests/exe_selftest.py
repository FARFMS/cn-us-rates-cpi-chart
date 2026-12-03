#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""exe_selftest.py — E1 exe 自检：dist/观澜.exe 的离线纵切验收
（REQUIREMENTS §6 的 B1/B2/B4/B5/S1/S2/S5/S6/S7 可脚本化部分）。

用法（在仓库根目录）:
    uv run --with openpyxl --with pywin32 python tests/exe_selftest.py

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
    E1-13（REQUIREMENTS §8 U6）exe 文件属性：FileVersion / ProductVersion ==
         1.1.0.0（app/AssemblyInfo.cs 三特性同设，与程序内「观澜 1.1」一致）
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

所有 exe 运行都带 --data-dir 临时目录（不写真实 %LOCALAPPDATA%），
截图/重建副本不写 dist/。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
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
PS = r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"
SERIES = ["中国利率", "中国CPI同比", "美国联邦基金利率", "美国CPI同比"]
SERIES_KEYS = ["cn_rate", "cn_cpi", "us_ff", "us_cpi"]
ALLOWED_ASSEMBLIES = {
    "mscorlib", "System", "System.Core", "System.Drawing", "System.Windows.Forms",
}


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
    ok = exe_field.startswith("观澜 ") and "1.1（第2段·联网更新）" in exe_field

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
    """E1-13（§8 U6）：exe 文件属性 FileVersion / ProductVersion == 1.1.0.0，
    与程序内「观澜 1.1」（dump-state 的 exe 字段）一致。"""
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
          and vi.get("FileVersion") == "1.1.0.0"
          and vi.get("ProductVersion") == "1.1.0.0")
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
def main() -> int:
    rep = {"exe": EXE, "exe_sha256": sha256_file(EXE), "steps": {}}
    results = []

    step_ok, exp, exp_months = step_builtin_vs_csv(rep["steps"])
    results.append(("builtin_vs_csv", step_ok))
    results.append(("builtin_vs_workbook", step_builtin_vs_workbook(rep["steps"], exp, exp_months)))
    results.append(("add_delete", step_add_delete(rep["steps"])))
    results.append(("hidden", step_hidden(rep["steps"])))
    results.append(("windows", step_windows(rep["steps"], exp, exp_months)))
    results.append(("custom_defaults", step_custom_defaults(rep["steps"], exp, exp_months)))
    results.append(("assemblies", step_assemblies(rep["steps"])))
    results.append(("no_pollution", step_no_pollution(rep["steps"])))
    results.append(("rebuild", step_rebuild(rep["steps"])))
    results.append(("rename", step_rename(rep["steps"])))
    results.append(("version", step_version(rep["steps"])))
    results.append(("icon", step_icon(rep["steps"])))
    results.append(("form_icon", step_form_icon(rep["steps"])))

    shot_ok, st_ref = step_screenshots(rep["steps"])
    results.append(("screenshots", shot_ok))
    # 注意不能用 `ok = ok and step(...)`（短路会让后续步骤不执行）
    results.append(("geometry", step_geometry(rep["steps"], st_ref)))
    results.append(("run_all_and_workbook", step_run_all(rep["steps"])))

    ok = all(v for _k, v in results)
    rep["PASS"] = ok
    print(json.dumps(rep, ensure_ascii=False, indent=1, default=str))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
