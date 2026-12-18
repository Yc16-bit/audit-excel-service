from __future__ import annotations

import hashlib
import json
import platform
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
INPUT_DIR = ROOT / "input"
HEADERS = ["Order ID", "Order Date", "SKU", "Quantity", "Channel"]
ALLOWED_SKUS = {"SKU-001", "SKU-002", "SKU-003"}
ALLOWED_CHANNELS = {"Online", "Offline", "Distributor"}
DAYS = {
    "2026-12-15": [
        ["00010001", "2026/12/15", "SKU-001", "2", "Online"],
        ["00010002", "2026-12-15", "SKU-002", "1", "Offline"],
        ["00010002", "2026-12-15", "SKU-002", "1", "Offline"],
        ["00010003", "2026-12-15", "SKU-001", "3", "Distributor"],
        ["00010004", "2026-12-15", "SKU-003", "0", "Online"],
        ["00010005", "2026-12-15", "", "4", "Online"],
    ],
    "2026-12-16": [
        ["00010006", "2026-12-16", "SKU-001", "1", "Online"],
        ["00010007", "2026-12-16", "SKU-002", "4", "Distributor"],
        ["00010008", "2026-12-16", "SKU-003", "2", "Online"],
        ["00010008", "2026-12-16", "SKU-003", "3", "Online"],
        ["00010009", "2026-13-01", "SKU-001", "2", "Online"],
        ["00010010", "2026-12-16", "SKU-003", "5", "Offline"],
    ],
    "2026-12-17": [
        ["00010011", "2026-12-17", "SKU-002", "2", "Online"],
        ["00010012", "2026-12-17", "SKU-002", "3", "Offline"],
        ["00010012", "2026-12-17", "SKU-003", "1", "Offline"],
        ["00010013", "2026-12-17", "SKU-999", "1", "Online"],
        ["00010014", "2026-12-14", "SKU-001", "1", "Online"],
        ["00010015", "2026-12-17", "SKU-001", "2", "Distributor"],
    ],
}
EXPECTED_REPORTS = {
    "2026-12-15": [
        ["2026-12-15", "SKU-001", 5, 2, 2],
        ["2026-12-15", "SKU-002", 1, 1, 1],
    ],
    "2026-12-16": [
        ["2026-12-16", "SKU-001", 1, 1, 1],
        ["2026-12-16", "SKU-002", 4, 1, 1],
        ["2026-12-16", "SKU-003", 5, 1, 1],
    ],
    "2026-12-17": [
        ["2026-12-17", "SKU-001", 2, 1, 1],
        ["2026-12-17", "SKU-002", 5, 2, 2],
        ["2026-12-17", "SKU-003", 1, 1, 1],
    ],
}


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def write_input(path: Path, rows: list[list[str]]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "orders"
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)
    for cell in sheet["B"][1:]:
        cell.number_format = "@"
    workbook.save(path)
    workbook.close()


def generate_inputs() -> dict[str, Path]:
    INPUT_DIR.mkdir(exist_ok=True)
    paths = {}
    for day, rows in DAYS.items():
        path = INPUT_DIR / f"orders_{day}.xlsx"
        write_input(path, rows)
        paths[day] = path
    return paths


def read_source(path: Path) -> list[dict]:
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        if workbook.sheetnames != ["orders"]:
            raise ValueError(f"输入工作表结构不符：{path.name}")
        sheet = workbook["orders"]
        sheet.reset_dimensions()
        iterator = sheet.iter_rows(values_only=True)
        headers = list(next(iterator))
        if headers != HEADERS:
            raise ValueError(f"输入表头不符：{path.name} -> {headers}")
        records = []
        for source_row, values in enumerate(iterator, start=2):
            row = dict(zip(HEADERS, values))
            row["源行号"] = source_row
            records.append(row)
        return records
    finally:
        workbook.close()


def normalize_date(value) -> tuple[str | None, str | None]:
    if value in (None, ""):
        return None, None
    raw = str(value)
    for fmt in ("%Y-%m-%d", "%Y/%m/%d"):
        try:
            return datetime.strptime(raw, fmt).strftime("%Y-%m-%d"), raw
        except ValueError:
            pass
    return None, raw


def anomaly(row: dict, kind: str, field: str, detail: str) -> dict:
    return {
        "源行号": row["源行号"],
        "异常类型": kind,
        "字段": field,
        "Order ID": row.get("Order ID") or "",
        "说明": detail,
    }


def process_day(path: Path, expected_day: str) -> dict:
    source_rows = read_source(path)
    anomalies = []
    changes = []
    candidates = []
    seen_signatures = {}

    for row in source_rows:
        signature = tuple(row.get(field) for field in HEADERS)
        if signature in seen_signatures:
            changes.append({
                "源行号": row["源行号"],
                "类型": "EXACT_DUPLICATE_REMOVED",
                "字段": "整行",
                "原值": f"与第{seen_signatures[signature]}行完全相同",
                "新值": "不纳入日报",
                "原因": "按事先约定规则去除完全重复行，并在变更日志留痕。",
            })
            continue
        seen_signatures[signature] = row["源行号"]

        missing = [field for field in HEADERS if row.get(field) in (None, "")]
        if missing:
            anomalies.append(anomaly(row, "MISSING_FIELD", ",".join(missing), "必填字段缺失；该行进异常清单，不进入汇总。"))
            continue

        normalized_date, raw_date = normalize_date(row["Order Date"])
        if normalized_date is None:
            anomalies.append(anomaly(row, "INVALID_DATE", "Order Date", f"无法按约定格式识别日期：{raw_date}；不猜测日期。"))
            continue
        if normalized_date != raw_date:
            changes.append({
                "源行号": row["源行号"],
                "类型": "DATE_FORMAT_STANDARDIZED",
                "字段": "Order Date",
                "原值": raw_date,
                "新值": normalized_date,
                "原因": "仅转换明确无歧义的YYYY/M/D为YYYY-MM-DD。",
            })
        if normalized_date != expected_day:
            anomalies.append(anomaly(row, "CROSS_DAY_RECORD", "Order Date", f"记录日期{normalized_date}不属于本批{expected_day}；不混入日报。"))
            continue

        try:
            quantity = int(str(row["Quantity"]))
        except ValueError:
            quantity = -1
        if quantity <= 0 or str(row["Quantity"]) != str(quantity):
            anomalies.append(anomaly(row, "INVALID_QUANTITY", "Quantity", f"数量必须为正整数，原值：{row['Quantity']}；不进入汇总。"))
            continue
        if row["SKU"] not in ALLOWED_SKUS:
            anomalies.append(anomaly(row, "UNKNOWN_SKU", "SKU", f"SKU不在双方确认字典中：{row['SKU']}；不猜测映射。"))
            continue
        if row["Channel"] not in ALLOWED_CHANNELS:
            anomalies.append(anomaly(row, "UNKNOWN_CHANNEL", "Channel", f"渠道不在双方确认字典中：{row['Channel']}；不猜测映射。"))
            continue

        cleaned = dict(row)
        cleaned["Order Date"] = normalized_date
        cleaned["Quantity"] = quantity
        candidates.append(cleaned)

    by_business_key = defaultdict(list)
    for row in candidates:
        by_business_key[(row["Order ID"], row["SKU"])].append(row)
    conflict_rows = set()
    for (order_id, sku), rows in by_business_key.items():
        if len(rows) > 1:
            for row in rows:
                conflict_rows.add(row["源行号"])
                anomalies.append(anomaly(row, "CONFLICTING_BUSINESS_KEY", "Order ID+SKU", f"业务键{order_id}+{sku}存在多条非完全相同记录；不取首条，整组不汇总。"))

    valid_rows = [row for row in candidates if row["源行号"] not in conflict_rows]
    grouped = defaultdict(lambda: {"quantity": 0, "orders": set(), "lines": 0})
    for row in valid_rows:
        group = grouped[row["SKU"]]
        group["quantity"] += row["Quantity"]
        group["orders"].add(row["Order ID"])
        group["lines"] += 1

    report_rows = [
        {
            "日期": expected_day,
            "SKU": sku,
            "销售数量": grouped[sku]["quantity"],
            "订单数": len(grouped[sku]["orders"]),
            "有效明细行数": grouped[sku]["lines"],
        }
        for sku in sorted(grouped)
    ]
    unique_orders = {row["Order ID"] for row in valid_rows}
    summary = [
        {"指标": "批次日期", "值": expected_day},
        {"指标": "源明细行数", "值": len(source_rows)},
        {"指标": "完全重复行移除数", "值": len(source_rows) - len(seen_signatures)},
        {"指标": "异常记录数", "值": len(anomalies)},
        {"指标": "纳入日报的有效明细行数", "值": len(valid_rows)},
        {"指标": "日报SKU行数", "值": len(report_rows)},
        {"指标": "销售数量合计", "值": sum(row["销售数量"] for row in report_rows)},
        {"指标": "全局唯一订单数", "值": len(unique_orders)},
        {"指标": "各SKU订单数之和", "值": sum(row["订单数"] for row in report_rows)},
    ]
    return {
        "date": expected_day,
        "source_rows": source_rows,
        "report_rows": report_rows,
        "summary": summary,
        "anomalies": anomalies,
        "changes": changes,
        "valid_rows": valid_rows,
        "unique_orders": unique_orders,
    }


def write_table(workbook: Workbook, title: str, headers: list[str], rows: list[dict]) -> None:
    sheet = workbook.create_sheet(title)
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(name="Arial", bold=True)
    for row in rows:
        values = [row.get(header, "") for header in headers]
        if len(values) != len(headers):
            raise ValueError(f"列数不一致：{title}")
        sheet.append(values)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{sheet.max_row}"
    for index, header in enumerate(headers, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = min(max(len(str(header)) + 4, 14), 46)
    if title == "源数据快照":
        for cell in sheet["B"][1:]:
            cell.number_format = "@"


def write_output(path: Path, result: dict) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    write_table(workbook, "日报", ["日期", "SKU", "销售数量", "订单数", "有效明细行数"], result["report_rows"])
    write_table(workbook, "汇总", ["指标", "值"], result["summary"])
    write_table(workbook, "异常清单", ["源行号", "异常类型", "字段", "Order ID", "说明"], result["anomalies"])
    write_table(workbook, "变更日志", ["源行号", "类型", "字段", "原值", "新值", "原因"], result["changes"])
    write_table(workbook, "源数据快照", ["源行号", *HEADERS], result["source_rows"])
    rules = [
        {"规则": "数据性质", "说明": "全部虚构、程序生成，不是客户资料或客户案例。"},
        {"规则": "业务键", "说明": "Order ID+SKU；同一订单允许包含不同SKU。"},
        {"规则": "完全重复行", "说明": "只保留一行进入日报，被移除行必须写入变更日志。"},
        {"规则": "业务键冲突", "说明": "非完全相同记录不取首条，整组不汇总并逐行进异常清单。"},
        {"规则": "日期", "说明": "仅接受YYYY-MM-DD和无歧义YYYY/M/D；跨日记录不混入本批。"},
        {"规则": "数量", "说明": "必须为正整数；零、负数、非整数或无法识别均不进入汇总。"},
        {"规则": "SKU和渠道", "说明": "仅使用双方确认字典，未知值不猜映射。"},
        {"规则": "订单计数", "说明": "每个SKU内按Order ID去重；全局订单数另行按全部有效明细去重，不把各SKU订单数简单相加。"},
        {"规则": "输出性质", "说明": "本演示生成固定结果值，不声称已验证交互式公式、宏或客户模板。"},
        {"规则": "范围", "说明": "只验证数量与订单数，不包含销售金额、成本、利润或财务口径。"},
    ]
    write_table(workbook, "规则说明", ["规则", "说明"], rules)
    workbook.save(path)
    workbook.close()


def normalized_workbook(path: Path) -> dict:
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        result = []
        for sheet in workbook.worksheets:
            sheet.reset_dimensions()
            rows = [list(row) for row in sheet.iter_rows(values_only=True)]
            result.append({"sheet": sheet.title, "rows": rows})
        return result
    finally:
        workbook.close()


def read_sheet(path: Path, name: str) -> list[list]:
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        sheet = workbook[name]
        sheet.reset_dimensions()
        return [list(row) for row in sheet.iter_rows(values_only=True)]
    finally:
        workbook.close()


def main() -> None:
    paths = generate_inputs()
    input_hashes_before = {day: sha256_file(path) for day, path in paths.items()}
    run_results = {}
    normalized_hashes = {}

    for run_name in ("run1", "run2"):
        output_dir = ROOT / run_name
        output_dir.mkdir(exist_ok=True)
        run_results[run_name] = {}
        normalized_hashes[run_name] = {}
        for day, path in paths.items():
            result = process_day(path, day)
            run_results[run_name][day] = result
            output_path = output_dir / f"销售订单日报_{day}.xlsx"
            write_output(output_path, result)
            normalized = normalized_workbook(output_path)
            payload = json.dumps(normalized, ensure_ascii=False, separators=(",", ":"), default=str)
            normalized_hashes[run_name][day] = hashlib.sha256(payload.encode("utf-8")).hexdigest()

    input_hashes_after = {day: sha256_file(path) for day, path in paths.items()}
    first = run_results["run1"]
    output_paths = {day: ROOT / "run1" / f"销售订单日报_{day}.xlsx" for day in DAYS}
    actual_reports = {day: read_sheet(path, "日报")[1:] for day, path in output_paths.items()}
    all_unique_orders = set().union(*(first[day]["unique_orders"] for day in DAYS))
    total_quantity = sum(row["销售数量"] for day in DAYS for row in first[day]["report_rows"])
    per_sku_order_sum = sum(row["订单数"] for day in DAYS for row in first[day]["report_rows"])
    total_anomalies = sum(len(first[day]["anomalies"]) for day in DAYS)
    total_changes = sum(len(first[day]["changes"]) for day in DAYS)
    total_valid_lines = sum(len(first[day]["valid_rows"]) for day in DAYS)
    source_snapshot = read_sheet(output_paths["2026-12-15"], "源数据快照")

    checks = {
        "三天日报均生成且可重新读取": all(path.exists() for path in output_paths.values()),
        "三天日报逐行符合手工预期": actual_reports == EXPECTED_REPORTS,
        "十八行源明细全部保留": sum(len(first[day]["source_rows"]) for day in DAYS) == 18,
        "销售数量合计为24": total_quantity == 24,
        "全局唯一订单数为9": len(all_unique_orders) == 9,
        "各SKU订单数之和为10且不冒充全局订单数": per_sku_order_sum == 10 and per_sku_order_sum != len(all_unique_orders),
        "同一订单不同SKU分别汇总": EXPECTED_REPORTS["2026-12-17"][1][3] == 2 and EXPECTED_REPORTS["2026-12-17"][2][3] == 1,
        "完全重复行只移除一次且留痕": len(first["2026-12-15"]["changes"]) == 2 and sum(c["类型"] == "EXACT_DUPLICATE_REMOVED" for c in first["2026-12-15"]["changes"]) == 1,
        "业务键冲突整组不汇总": first["2026-12-16"]["report_rows"][2]["销售数量"] == 5,
        "零数量未进入汇总": any(a["异常类型"] == "INVALID_QUANTITY" for a in first["2026-12-15"]["anomalies"]),
        "缺失SKU未进入汇总": any(a["异常类型"] == "MISSING_FIELD" for a in first["2026-12-15"]["anomalies"]),
        "非法月份未进入汇总": any(a["异常类型"] == "INVALID_DATE" for a in first["2026-12-16"]["anomalies"]),
        "未知SKU未猜测映射": any(a["异常类型"] == "UNKNOWN_SKU" for a in first["2026-12-17"]["anomalies"]),
        "跨日记录未混入日报": any(a["异常类型"] == "CROSS_DAY_RECORD" for a in first["2026-12-17"]["anomalies"]),
        "订单号前导准确保留": source_snapshot[1][1] == "00010001",
        "异常总数符合预期": total_anomalies == 7,
        "变更日志总数符合预期": total_changes == 2,
        "有效明细行数符合预期": total_valid_lines == 10,
        "两次运行三天业务结果哈希均一致": normalized_hashes["run1"] == normalized_hashes["run2"],
        "三份源文件均未修改": input_hashes_before == input_hashes_after,
    }

    report = {
        "data_classification": "全部虚构、程序生成、非客户资料",
        "environment": {
            "python": platform.python_version(),
            "platform": platform.platform(),
            "openpyxl": openpyxl.__version__,
        },
        "scope": "连续3天固定结构销售订单，数量与订单数日报，不含销售金额或财务口径",
        "source_rows": 18,
        "valid_detail_rows": total_valid_lines,
        "report_rows": sum(len(first[day]["report_rows"]) for day in DAYS),
        "anomalies": total_anomalies,
        "changes": total_changes,
        "total_quantity": total_quantity,
        "global_unique_orders": len(all_unique_orders),
        "per_sku_order_sum": per_sku_order_sum,
        "normalized_output_sha256": normalized_hashes,
        "input_sha256_before": input_hashes_before,
        "input_sha256_after": input_hashes_after,
        "checks": checks,
        "passed": all(checks.values()),
        "not_covered": [
            "真实客户文件、客户公式或手工模板",
            "销售金额、成本、利润或其他财务口径",
            "Excel/WPS人工兼容性",
            "交互式公式、宏和复杂格式",
            "大数据量性能",
            "商业获客、订单或收入",
        ],
    }
    report_path = ROOT / "test_report.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "passed": report["passed"],
        "checks": checks,
        "source_rows": 18,
        "valid_detail_rows": total_valid_lines,
        "report_rows": report["report_rows"],
        "anomalies": total_anomalies,
        "changes": total_changes,
        "total_quantity": total_quantity,
        "global_unique_orders": len(all_unique_orders),
        "per_sku_order_sum": per_sku_order_sum,
        "normalized_output_sha256": normalized_hashes,
        "report": str(report_path),
    }, ensure_ascii=False, indent=2))
    if not report["passed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
