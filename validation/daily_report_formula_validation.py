from __future__ import annotations

import hashlib
import importlib.util
import json
import os
import subprocess
import sys
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font

ROOT = Path(__file__).resolve().parent
BASE_SCRIPT = ROOT / "sales_daily_report_validation.py"
if not BASE_SCRIPT.exists():
    BASE_SCRIPT = ROOT / "validate_daily_report.py"
SPEC = importlib.util.spec_from_file_location("daily_base", BASE_SCRIPT)
BASE = importlib.util.module_from_spec(SPEC)
assert SPEC.loader is not None
SPEC.loader.exec_module(BASE)


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def build_formula_workbook(path: Path) -> None:
    paths = BASE.generate_inputs()
    result = BASE.process_day(paths["2026-12-17"], "2026-12-17")
    valid_rows = result["valid_rows"]
    seen_in_sku = set()
    seen_globally = set()
    detail_rows = []
    for row in valid_rows:
        sku_key = (row["Order ID"], row["SKU"])
        sku_first = 0 if sku_key in seen_in_sku else 1
        global_first = 0 if row["Order ID"] in seen_globally else 1
        seen_in_sku.add(sku_key)
        seen_globally.add(row["Order ID"])
        detail_rows.append({**row, "SKU订单首次标记": sku_first, "全局订单首次标记": global_first})

    workbook = Workbook()
    report = workbook.active
    report.title = "日报"
    report.append(["日期", "SKU", "销售数量", "订单数", "有效明细行数"])
    last_detail_row = len(detail_rows) + 1
    for index, sku in enumerate(("SKU-001", "SKU-002", "SKU-003"), start=2):
        report.cell(index, 1, "2026-12-17")
        report.cell(index, 2, sku)
        report.cell(index, 3, f"=SUMIFS('有效明细'!$D$2:$D${last_detail_row},'有效明细'!$C$2:$C${last_detail_row},B{index})")
        report.cell(index, 4, f"=SUMIFS('有效明细'!$F$2:$F${last_detail_row},'有效明细'!$C$2:$C${last_detail_row},B{index})")
        report.cell(index, 5, f"=COUNTIF('有效明细'!$C$2:$C${last_detail_row},B{index})")

    summary = workbook.create_sheet("汇总")
    summary.append(["指标", "值"])
    summary.append(["销售数量合计", "=SUM(日报!C2:C4)"])
    summary.append(["各SKU订单数之和", "=SUM(日报!D2:D4)"])
    summary.append(["全局唯一订单数", f"=SUM('有效明细'!G2:G{last_detail_row})"])

    detail = workbook.create_sheet("有效明细")
    detail_headers = [*BASE.HEADERS, "SKU订单首次标记", "全局订单首次标记"]
    detail.append(detail_headers)
    for row in detail_rows:
        detail.append([row.get(header, "") for header in detail_headers])
    for cell in detail["A"][1:]:
        cell.number_format = "@"

    rules = workbook.create_sheet("规则说明")
    rules.append(["规则", "说明"])
    rules.append(["数据", "全部虚构；使用已通过20项检查的第3天有效明细。"])
    rules.append(["SKU订单首次标记", "同一Order ID+SKU只在首条有效明细记1，用于SKU内订单去重。"])
    rules.append(["全局订单首次标记", "同一Order ID只在全批首条有效明细记1，用于全局订单去重。"])
    rules.append(["限制", "只验证SUMIFS、COUNTIF、SUM及辅助标记，不覆盖客户复杂公式或WPS人工兼容。"])

    for sheet in workbook.worksheets:
        for cell in sheet[1]:
            cell.font = Font(name="Arial", bold=True)
        sheet.freeze_panes = "A2"
    workbook.save(path)
    workbook.close()


def main() -> None:
    output = ROOT / "日报公式验证_2026-12-17.xlsx"
    build_formula_workbook(output)
    source_hash_before = sha256_file(output)

    formula_book = openpyxl.load_workbook(output, read_only=True, data_only=False, keep_links=False)
    try:
        formulas = {
            "数量公式": formula_book["日报"]["C2"].value,
            "SKU订单数公式": formula_book["日报"]["D2"].value,
            "明细行数公式": formula_book["日报"]["E2"].value,
            "全局订单数公式": formula_book["汇总"]["B4"].value,
        }
    finally:
        formula_book.close()

    recalc_script = os.environ.get("SHEET_RECALCULATE_SCRIPT")
    if not recalc_script:
        result = {
            "status": "generation_only",
            "message": "已生成公式工作簿；设置SHEET_RECALCULATE_SCRIPT为受控重算适配脚本后才执行结果验收。",
            "formulas": formulas,
        }
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return

    command = [
        sys.executable,
        recalc_script,
        str(output),
        "--read-range", "日报!A1:E4",
        "--read-range", "汇总!A1:B4",
    ]
    completed = subprocess.run(command, check=True, capture_output=True, text=True)
    receipt = json.loads(completed.stdout)
    values = {item["range"]: item["values"] for item in receipt["ranges"]}
    errors = [cell for item in receipt["ranges"] for cell in item["error_cells"]]
    report_values = values["A1:E4"]
    summary_values = values["A1:B4"]
    checks = {
        "公式真实写入": all(isinstance(value, str) and value.startswith("=") for value in formulas.values()),
        "无公式错误单元格": errors == [],
        "日报公式重算逐行符合预期": report_values[1:] == BASE.EXPECTED_REPORTS["2026-12-17"],
        "数量合计公式重算为8": summary_values[1][1] == 8,
        "各SKU订单数之和公式重算为4": summary_values[2][1] == 4,
        "全局唯一订单数公式重算为3": summary_values[3][1] == 3,
        "重算过程未覆盖公式源文件": sha256_file(output) == source_hash_before,
    }
    result = {
        "data_classification": "全部虚构、程序生成、非客户资料",
        "status": "recalculated",
        "engine": "由受控适配脚本调用LibreOffice；取值副本不作为交付源文件",
        "formula_source_sha256_before": source_hash_before,
        "formula_source_sha256_after": sha256_file(output),
        "formulas": formulas,
        "report_values": report_values,
        "summary_values": summary_values,
        "error_cells": errors,
        "checks": checks,
        "passed": all(checks.values()),
        "not_covered": ["真实客户公式", "WPS人工兼容", "宏或复杂格式", "商业获客、订单或收入"],
    }
    report_path = ROOT / "formula_test_report.json"
    report_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if not result["passed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
