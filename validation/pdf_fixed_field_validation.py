from __future__ import annotations

import hashlib
import json
import platform
import re
from collections import defaultdict
from pathlib import Path

import openpyxl
import pymupdf
import reportlab
from openpyxl import Workbook
from openpyxl.styles import Font
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent
INPUT_DIR = ROOT / "input"
OUTPUT_DIR = ROOT / "output"
FIELDS = ("Title", "Policy Number", "Effective Date", "Owner", "Status")
FIELD_RE = re.compile(r"^\s*(Title|Policy Number|Effective Date|Owner|Status)\s*:\s*(.*?)\s*$")


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def create_pdf(path: Path, pages: list[dict[str, str | None]], blank: bool = False) -> None:
    pdf = canvas.Canvas(str(path), pagesize=letter)
    width, height = letter
    if blank:
        pdf.showPage()
    else:
        for page_index, values in enumerate(pages, start=1):
            pdf.setFont("Helvetica-Bold", 14)
            heading = "Synthetic Policy Record" if page_index == 1 else "Synthetic Policy Record - Continuation"
            pdf.drawString(72, height - 72, heading)
            pdf.setFont("Helvetica", 9)
            pdf.drawString(72, height - 90, "SYNTHETIC TEST DATA - NOT A CUSTOMER DOCUMENT")
            y = height - 125
            pdf.setFont("Helvetica", 11)
            for field in FIELDS:
                value = values.get(field)
                if value is None:
                    continue
                pdf.drawString(72, y, f"{field}: {value}")
                y -= 24
            pdf.showPage()
    pdf.save()


def generate_inputs() -> list[Path]:
    INPUT_DIR.mkdir(exist_ok=True)
    OUTPUT_DIR.mkdir(exist_ok=True)
    cases = [
        ("P-001.pdf", [{"Title": "Equipment Warranty", "Policy Number": "00012345", "Effective Date": "2026-12-01", "Owner": "Demo Owner A", "Status": "Active"}], False),
        ("P-002.pdf", [{"Title": "Calibration Coverage", "Policy Number": "00012346", "Effective Date": "2026-12-02", "Owner": "Demo Owner B", "Status": "Active"}], False),
        ("P-003.pdf", [{"Title": "Duplicate Key Example", "Policy Number": "00012345", "Effective Date": "2026-12-03", "Owner": "Demo Owner C", "Status": "Pending"}], False),
        ("P-004.pdf", [{"Title": "Missing Date Example", "Policy Number": "00012347", "Effective Date": None, "Owner": "Demo Owner D", "Status": "Active"}], False),
        ("P-005.pdf", [
            {"Title": "Conflicting Status Example", "Policy Number": "00012348", "Effective Date": "2026-12-05", "Owner": "Demo Owner E", "Status": "Active"},
            {"Status": "Suspended"},
        ], False),
        ("P-006.pdf", [], True),
    ]
    paths = []
    for filename, pages, blank in cases:
        path = INPUT_DIR / filename
        create_pdf(path, pages, blank=blank)
        paths.append(path)
    return paths


def extract_batch(paths: list[Path]) -> tuple[list[dict], list[dict], list[dict]]:
    records: list[dict] = []
    field_sources: list[dict] = []
    anomalies: list[dict] = []

    for path in paths:
        with pymupdf.open(path) as document:
            page_texts = [page.get_text("text", sort=True) for page in document]

        occurrences: dict[str, list[dict]] = defaultdict(list)
        for page_number, text in enumerate(page_texts, start=1):
            for line in text.splitlines():
                match = FIELD_RE.match(line)
                if match:
                    occurrences[match.group(1)].append({
                        "page": page_number,
                        "value": match.group(2),
                    })

        record = {"源文件": path.name, "来源页码": ""}
        source_pages = sorted({item["page"] for items in occurrences.values() for item in items})
        record["来源页码"] = ";".join(str(page) for page in source_pages)

        if not any(text.strip() for text in page_texts):
            anomalies.append({
                "源文件": path.name,
                "页码": "1",
                "异常类型": "NO_TEXT_LAYER",
                "字段": "",
                "说明": "未检测到可提取文本层；不执行OCR，不猜测内容。",
            })

        for field in FIELDS:
            items = occurrences.get(field, [])
            nonempty_values = [item["value"] for item in items if item["value"] != ""]
            distinct_values = list(dict.fromkeys(nonempty_values))
            has_blank = len(nonempty_values) != len(items)

            if not items or not nonempty_values:
                record[field] = ""
                anomalies.append({
                    "源文件": path.name,
                    "页码": ";".join(str(item["page"]) for item in items),
                    "异常类型": "MISSING_FIELD",
                    "字段": field,
                    "说明": "字段缺失或为空；保持空白，不补猜。",
                })
                continue

            if has_blank or len(distinct_values) != 1:
                record[field] = ""
                anomalies.append({
                    "源文件": path.name,
                    "页码": ";".join(str(item["page"]) for item in items),
                    "异常类型": "CONFLICTING_FIELD",
                    "字段": field,
                    "说明": "同一字段存在空值或多个不同值；不取首个值，留待确认。",
                })
                continue

            record[field] = distinct_values[0]
            for item in items:
                field_sources.append({
                    "源文件": path.name,
                    "字段": field,
                    "页码": item["page"],
                    "提取值": item["value"],
                })
            if len(items) > 1:
                anomalies.append({
                    "源文件": path.name,
                    "页码": ";".join(str(item["page"]) for item in items),
                    "异常类型": "REPEATED_FIELD",
                    "字段": field,
                    "说明": "字段重复出现但值一致；保留结果并提示复核。",
                })

        records.append(record)

    by_policy: dict[str, list[str]] = defaultdict(list)
    for record in records:
        if record["Policy Number"]:
            by_policy[record["Policy Number"]].append(record["源文件"])
    for policy_number, filenames in by_policy.items():
        if len(filenames) > 1:
            for filename in filenames:
                anomalies.append({
                    "源文件": filename,
                    "页码": "",
                    "异常类型": "DUPLICATE_BUSINESS_KEY",
                    "字段": "Policy Number",
                    "说明": f"业务键 {policy_number} 同时出现于：{', '.join(filenames)}；不删除记录。",
                })

    return records, field_sources, anomalies


def write_table_sheet(workbook: Workbook, title: str, headers: list[str], rows: list[dict]) -> None:
    sheet = workbook.create_sheet(title)
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in rows:
        values = [row.get(header, "") for header in headers]
        if len(values) != len(headers):
            raise ValueError(f"列数不一致：{title}")
        sheet.append(values)
    sheet.freeze_panes = "A2"
    if sheet.max_row >= 1:
        sheet.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(headers))}{sheet.max_row}"
    for index, header in enumerate(headers, start=1):
        width = min(max(len(str(header)) + 4, 14), 42)
        sheet.column_dimensions[openpyxl.utils.get_column_letter(index)].width = width


def write_output(path: Path, records: list[dict], field_sources: list[dict], anomalies: list[dict]) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    write_table_sheet(workbook, "结构化结果", ["源文件", "来源页码", *FIELDS], records)
    write_table_sheet(workbook, "字段来源", ["源文件", "字段", "页码", "提取值"], field_sources)
    write_table_sheet(workbook, "异常清单", ["源文件", "页码", "异常类型", "字段", "说明"], anomalies)

    duplicate_values = {
        anomaly["说明"].split("同时出现于", 1)[0]
        for anomaly in anomalies
        if anomaly["异常类型"] == "DUPLICATE_BUSINESS_KEY"
    }
    summary_rows = [
        {"指标": "输入PDF文件数", "值": len(records)},
        {"指标": "结构化结果记录数", "值": len(records)},
        {"指标": "成功提取的字段来源数", "值": len(field_sources)},
        {"指标": "异常清单记录数", "值": len(anomalies)},
        {"指标": "无文本层文件数", "值": sum(a["异常类型"] == "NO_TEXT_LAYER" for a in anomalies)},
        {"指标": "重复业务键涉及记录数", "值": sum(a["异常类型"] == "DUPLICATE_BUSINESS_KEY" for a in anomalies)},
        {"指标": "重复业务键值组数", "值": len(duplicate_values)},
    ]
    write_table_sheet(workbook, "汇总", ["指标", "值"], summary_rows)

    rules = [
        {"规则": "数据性质", "说明": "全部为程序生成的虚构文本，不是客户资料或客户案例。"},
        {"规则": "适用范围", "说明": "同一固定模板的文本型PDF；每份文件按一条策略记录处理。"},
        {"规则": "字段范围", "说明": ", ".join(FIELDS)},
        {"规则": "缺失", "说明": "保持空白并进入异常清单，不猜值。"},
        {"规则": "冲突", "说明": "同一字段多个不同值时不取首个值，保持空白并进入异常清单。"},
        {"规则": "重复业务键", "说明": "标记所有相关记录，不静默删除。"},
        {"规则": "无文本层", "说明": "明确拒收，不执行OCR。"},
        {"规则": "来源追溯", "说明": "成功提取的字段记录源文件名和页码。"},
    ]
    write_table_sheet(workbook, "规则说明", ["规则", "说明"], rules)
    workbook.save(path)
    workbook.close()


def normalized_workbook_hash(path: Path) -> str:
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        normalized = []
        for sheet in workbook.worksheets:
            sheet.reset_dimensions()
            rows = [[cell for cell in row] for row in sheet.iter_rows(values_only=True)]
            normalized.append({"sheet": sheet.title, "rows": rows})
        payload = json.dumps(normalized, ensure_ascii=False, separators=(",", ":"), default=str)
        return hashlib.sha256(payload.encode("utf-8")).hexdigest()
    finally:
        workbook.close()


def read_records(path: Path) -> list[dict]:
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        sheet = workbook["结构化结果"]
        sheet.reset_dimensions()
        iterator = sheet.iter_rows(values_only=True)
        headers = list(next(iterator))
        return [dict(zip(headers, row)) for row in iterator]
    finally:
        workbook.close()


def main() -> None:
    paths = generate_inputs()
    input_hashes_before = {path.name: sha256_file(path) for path in paths}

    output_hashes = []
    for run_number in (1, 2):
        records, field_sources, anomalies = extract_batch(paths)
        output_path = OUTPUT_DIR / f"模拟PDF结构化结果_第{run_number}次.xlsx"
        write_output(output_path, records, field_sources, anomalies)
        output_hashes.append(normalized_workbook_hash(output_path))

    input_hashes_after = {path.name: sha256_file(path) for path in paths}
    output_records = read_records(OUTPUT_DIR / "模拟PDF结构化结果_第1次.xlsx")
    by_name = {record["源文件"]: record for record in output_records}

    checks = {
        "六份输入均保留为六条结果记录": len(output_records) == 6,
        "编号前导准确保留": by_name["P-001.pdf"]["Policy Number"] == "00012345",
        "缺失日期不猜值": by_name["P-004.pdf"]["Effective Date"] in (None, ""),
        "冲突状态不取首个值": by_name["P-005.pdf"]["Status"] in (None, ""),
        "冲突记录保留跨页来源": by_name["P-005.pdf"]["来源页码"] == "1;2",
        "无文本层明确标记": any(a["源文件"] == "P-006.pdf" and a["异常类型"] == "NO_TEXT_LAYER" for a in anomalies),
        "重复业务键标记所有相关记录": sorted(a["源文件"] for a in anomalies if a["异常类型"] == "DUPLICATE_BUSINESS_KEY") == ["P-001.pdf", "P-003.pdf"],
        "重复业务键未静默删除": by_name["P-001.pdf"]["Policy Number"] == by_name["P-003.pdf"]["Policy Number"] == "00012345",
        "字段来源数量符合预期": len(field_sources) == 23,
        "异常数量符合预期": len(anomalies) == 10,
        "重复运行业务结果哈希一致": output_hashes[0] == output_hashes[1],
        "源PDF未被修改": input_hashes_before == input_hashes_after,
    }

    report = {
        "data_classification": "全部虚构、程序生成、非客户资料",
        "environment": {
            "python": platform.python_version(),
            "platform": platform.platform(),
            "pymupdf": pymupdf.VersionBind,
            "reportlab": reportlab.Version,
            "openpyxl": openpyxl.__version__,
        },
        "scope": "同模板文本型PDF，每份文件一条记录，5个固定字段",
        "input_files": len(paths),
        "output_records": len(output_records),
        "field_sources": len(field_sources),
        "anomalies": len(anomalies),
        "normalized_output_sha256": output_hashes,
        "input_sha256_before": input_hashes_before,
        "input_sha256_after": input_hashes_after,
        "checks": checks,
        "passed": all(checks.values()),
        "not_covered": [
            "真实客户PDF",
            "扫描件、手写或OCR",
            "多模板和任意版式",
            "超大批量性能",
            "复杂表格结构",
            "商业获客、订单或收入",
        ],
    }
    report_path = ROOT / "test_report.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "passed": report["passed"],
        "checks": checks,
        "input_files": len(paths),
        "output_records": len(output_records),
        "field_sources": len(field_sources),
        "anomalies": len(anomalies),
        "normalized_output_sha256": output_hashes,
        "report": str(report_path),
    }, ensure_ascii=False, indent=2))
    if not report["passed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
