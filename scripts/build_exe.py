#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""build_exe.py — 从 data/ 生成内置数据快照并用 Windows 自带 csc 编译单文件 exe。

用法（在仓库根目录）:
    python scripts/build_exe.py                # 产物 dist/观澜.exe
    python scripts/build_exe.py --out <路径>   # 编译到别的位置（自测用）

步骤:
    1. 复用 scripts/build_workbook.py 的 load_all()（利率生效日→月值等口径）
       生成 data/merged/builtin.csv；
    2. 调 C:\\Windows\\Microsoft.NET\\Framework64\\v4.0.30319\\csc.exe 把 app/*.cs
       连同快照（嵌入资源 CnUs.BuiltinCsv）、app/观澜.ico（嵌入资源 CnUs.AppIcon，
       运行期由 MainForm 赋给 Form.Icon——REQUIREMENTS §10：标题栏/任务栏/
       Alt+Tab 不随 /win32icon 变，须显式赋 Icon）、app/app.manifest、以及
       data/raw/sz_index_399001_daily.csv（嵌入资源 CnUs.SzIndexCsv，REQUIREMENTS
       §11 S1/S3：深证成指日线，app/IndexSeries.cs 运行期读取；文件缺失时报错
       退出，不静默产出无指数的 exe）编成单文件 WinForms exe，并以 /win32icon
       嵌入 app/观澜.ico（exe 文件图标：资源管理器/文件属性用；app/观澜.ico 由
       scripts/make_icon.py 从仓库根 观澜.png 生成，仅重建图标时需要 Pillow——
       构建只读现成 .ico）。
    产物不依赖 Python：数据以资源编进 exe，运行期零第三方组件。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import argparse
import glob
import hashlib
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import build_workbook as bw  # noqa: E402  与工作簿同一套数据展开口径

CSC_DEFAULT = r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
SNAPSHOT = os.path.join(PROJ, "data", "merged", "builtin.csv")
SERIES_KEYS = ["cn_rate", "cn_cpi", "us_ff", "us_cpi"]
# §11 S1/S3：深证成指日线基准文件（表头 date,close，与嵌入资源 CnUs.SzIndexCsv 同一份）
SZ_CSV = os.path.join(PROJ, "data", "raw", "sz_index_399001_daily.csv")


def gen_snapshot(data_dir: str, out_csv: str) -> int:
    data = bw.load_all(data_dir)
    months = data["months"]
    os.makedirs(os.path.dirname(out_csv), exist_ok=True)
    n = 0
    with open(out_csv, "w", encoding="utf-8", newline="\n") as f:
        f.write("month,cn_rate,cn_cpi,us_ff,us_cpi\n")
        for i, m in enumerate(months):
            vals = []
            for k in SERIES_KEYS:
                v = data[k][i]
                vals.append("" if v is None else repr(v))
            f.write(m.isoformat()[:7] + "," + ",".join(vals) + "\n")
            n += 1
    return n


def run_csc(csc: str, out_exe: str) -> None:
    srcs = sorted(glob.glob(os.path.join(PROJ, "app", "*.cs")))
    if not srcs:
        sys.exit("[build_exe] app/ 下没有 .cs 源文件")
    manifest = os.path.normpath(os.path.join(PROJ, "app", "app.manifest"))
    icon = os.path.normpath(os.path.join(PROJ, "app", "观澜.ico"))
    snapshot = os.path.normpath(SNAPSHOT)
    sz_csv = os.path.normpath(SZ_CSV)
    if not os.path.exists(manifest):
        sys.exit("[build_exe] 缺少清单 " + manifest)
    if not os.path.exists(icon):
        sys.exit("[build_exe] 缺少图标 " + icon
                 + "（REQUIREMENTS §9：先 uv run --with pillow python "
                   "scripts/make_icon.py 生成，不静默产出无图标 exe）")
    if not os.path.exists(sz_csv):
        sys.exit("[build_exe] 缺少深证成指日线基准文件 " + sz_csv
                 + "（REQUIREMENTS §11 S1/S3：嵌入资源 CnUs.SzIndexCsv 的数据源，"
                   "不静默产出无指数的 exe）")
    args = [
        csc, "/nologo", "/target:winexe", "/platform:anycpu", "/optimize+",
        "/codepage:65001", "/utf8output",
        "/win32manifest:" + manifest,
        "/win32icon:" + icon,
        "/resource:" + snapshot + ",CnUs.BuiltinCsv",
        "/resource:" + sz_csv + ",CnUs.SzIndexCsv",   # §11：深证成指日线（app/IndexSeries.cs 读取）
        "/resource:" + icon + ",CnUs.AppIcon",   # §10：Form.Icon 运行期从这读
        "/out:" + os.path.normpath(out_exe),
        "/r:System.dll", "/r:System.Core.dll",
        "/r:System.Drawing.dll", "/r:System.Windows.Forms.dll",
    ] + [os.path.normpath(s) for s in srcs]
    p = subprocess.run(args, cwd=PROJ, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    if p.stdout.strip():
        print(p.stdout.strip())
    if p.returncode != 0:
        sys.exit("[build_exe] csc 失败(%d):\n%s" % (p.returncode, p.stderr))


def main() -> int:
    ap = argparse.ArgumentParser(description="构建《观澜》单文件 exe")
    ap.add_argument("--data-dir", default=os.path.join(PROJ, "data", "raw"))
    ap.add_argument("--out", default=os.path.join(PROJ, "dist", "观澜.exe"))
    ap.add_argument("--csc", default=CSC_DEFAULT)
    args = ap.parse_args()

    if not os.path.exists(args.csc):
        sys.exit("[build_exe] 找不到编译器 %s（要求使用 Windows 自带 csc）" % args.csc)

    out_abs = os.path.abspath(args.out)
    n = gen_snapshot(args.data_dir, SNAPSHOT)
    os.makedirs(os.path.dirname(out_abs), exist_ok=True)
    run_csc(args.csc, out_abs)

    with open(out_abs, "rb") as f:
        digest = hashlib.sha256(f.read()).hexdigest()
    with open(os.path.normpath(SZ_CSV), "rb") as f:
        sz_rows = f.read().decode("utf-8").count("\n") - 1   # 表头除外
    print(json.dumps({
        "out": out_abs,
        "rows": n,
        "sz_rows": sz_rows,
        "size": os.path.getsize(out_abs),
        "sha256": digest,
        "snapshot": SNAPSHOT,
        "sz_index_csv": SZ_CSV,
    }, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
