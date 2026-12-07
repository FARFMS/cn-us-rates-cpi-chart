#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
run_all.py — 自检总入口：结构 → 数据 → COM 交互，三个脚本依次跑并汇总。

用法（在仓库根目录）:
    uv run --with openpyxl --with pywin32 --with pillow python tests/run_all.py [工作簿路径]

COM 阶段会短暂弹出 Excel 窗口（Export 需要可见渲染），结束自动关闭，属预期。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import json
import os
import subprocess
import sys
from typing import Any

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
DEFAULT_WB = os.path.join(PROJ, "观澜.xlsx")

STAGES = [
    ("structure", [sys.executable, os.path.join(HERE, "verify_structure.py")]),
    ("data", [sys.executable, os.path.join(HERE, "verify_data.py")]),
    ("com", [sys.executable, os.path.join(HERE, "verify_com.py")]),
    # workflow 阶段：校验 update-snapshot.yml 推送步骤 known_hosts 的 GitHub 主机公钥
    # 三行（防手抄改坏；传入的工作簿路径参数被该脚本忽略）
    ("workflow", [sys.executable, os.path.join(HERE, "verify_workflow.py")]),
]


def main() -> int:
    wb_path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_WB
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    summary: dict[str, Any] = {"workbook": wb_path, "stages": {}}
    ok = True
    for name, cmd in STAGES:
        p = subprocess.run(cmd + [os.path.abspath(wb_path)], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", cwd=PROJ, env=env)
        passed = None
        try:
            out = p.stdout[p.stdout.find("{"):]
            data = json.loads(out)
            passed = bool(data.get("PASS"))
            summary["stages"][name] = {"exit": p.returncode, "PASS": passed}
        except Exception:
            summary["stages"][name] = {"exit": p.returncode, "PASS": None,
                                       "stderr_tail": p.stderr[-400:], "stdout_tail": p.stdout[-400:]}
            ok = False
            continue
        ok = ok and passed and p.returncode == 0
    summary["PASS"] = ok
    print(json.dumps(summary, ensure_ascii=False, indent=1))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
