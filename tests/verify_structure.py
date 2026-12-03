#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
verify_structure.py — V1 结构自检：表/维度/图表数、无宏、无外部链接。

用法:
    uv run --with openpyxl python tests/verify_structure.py [工作簿路径]

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import json
import os
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT = os.path.join(os.path.dirname(HERE), "观澜.xlsx")

def main() -> int:
    path = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else DEFAULT)
    checks: dict[str, object] = {"path": path, "exists": os.path.exists(path)}
    ok = True

    if not os.path.exists(path):
        print(json.dumps(checks, ensure_ascii=False, indent=1))
        return 2

    # ---- zip 级检查：无宏、无外部链接
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        checks["no_vbaProject"] = not any("vbaProject" in n for n in names)
        checks["no_externalLinks"] = not any(n.startswith("xl/externalLinks") for n in names)
        checks["chart_xml_count"] = sum(1 for n in names if n.startswith("xl/charts/chart") and n.endswith(".xml"))
        # 表单控件（复选框）不是宏：确认它们以 vml/ctrlProps 形式存在
        checks["has_form_controls"] = any("ctrlProps" in n or "vmlDrawing" in n for n in names)
        workbook_xml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
        checks["no_externalReferences"] = "externalReference" not in workbook_xml
        # 独审（测试覆盖缺口1）：文件属性标题写「观澜」（REQUIREMENTS §7 T2）。
        # 标题回退旧名时这里变 False，测试转红。
        core_xml = z.read("docProps/core.xml").decode("utf-8", "ignore")
        checks["doc_title"] = "<dc:title>观澜</dc:title>" in core_xml
        # 定义名称存在性（sheet 级名称在 workbook.xml 中带 localSheetId）
        for nm in ("chtX", "chtCNRate", "chtCNCPI", "chtUSFF", "chtUSCPI"):
            checks[f"name_{nm}"] = f'name="{nm}"' in workbook_xml

    # ---- openpyxl 级检查
    from openpyxl import load_workbook

    wb = load_workbook(path)
    checks["sheet_names"] = wb.sheetnames
    checks["sheet_order_ok"] = wb.sheetnames == ["总览", "数据", "说明", "计算"]
    wsV, wsD, wsS, wsC = (wb[n] for n in ("总览", "数据", "说明", "计算"))
    checks["数据_dims"] = wsD.dimensions
    checks["数据_freeze"] = wsD.freeze_panes
    checks["计算_hidden"] = wsC.sheet_state == "hidden"
    checks["总览_gridlines_off"] = not wsV.sheet_view.showGridLines
    dvs = wsV.data_validations.dataValidation
    checks["总览_DV_list"] = bool(dvs) and any(dv.type == "list" for dv in dvs)
    presets = dvs[0].formula1 if dvs else ""
    checks["总览_DV_presets"] = presets
    checks["数据_C1_comment"] = wsD["C1"].comment is not None
    # 独审（测试覆盖缺口1）：总览/说明页标题统一写法（REQUIREMENTS §7 T2、7.4）。
    # 标题回退旧名时这里变 False，测试转红。
    checks["总览_B1_title"] = wsV["B1"].value == "观澜 · 中美利率与 CPI 四曲线"
    checks["说明_B1_title"] = wsS["B1"].value == "观澜 · 中美利率与 CPI 四曲线 · 使用说明"
    # 数量级一致性
    checks["数据_rows"] = wsD.max_row - 1
    # 图表在总览
    checks["总览_chart_count"] = len(getattr(wsV, "_charts", []))
    # 单元格公式抽查（读公式需非 data_only）
    checks["reading_formulas"] = {
        "B6": wsV["B6"].value,
        "I10": wsV["I10"].value,
        "计算B6": wsC["B6"].value,
        "计算B14": wsC["B14"].value,
    }

    for key in ("no_vbaProject", "no_externalLinks", "no_externalReferences",
                "doc_title", "总览_B1_title", "说明_B1_title",
                "sheet_order_ok", "数据_freeze", "计算_hidden", "总览_gridlines_off",
                "总览_DV_list", "数据_C1_comment"):
        ok = ok and bool(checks.get(key))
    for nm in ("chtX", "chtCNRate", "chtCNCPI", "chtUSFF", "chtUSCPI"):
        ok = ok and bool(checks.get(f"name_{nm}"))
    ok = ok and checks["chart_xml_count"] == 1 and checks["总览_chart_count"] == 1

    checks["PASS"] = ok
    print(json.dumps(checks, ensure_ascii=False, indent=1, default=str))
    return 0 if ok else 1

if __name__ == "__main__":
    sys.exit(main())
