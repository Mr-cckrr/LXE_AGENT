"""Read and validate the original Mabang workbook for inventory reconciliation."""

from __future__ import annotations

from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation
import math
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


IDENTITY_HEADERS = ("库存SKU", "库存SKU中文名称", "仓库名称")
QUANTITY_HEADERS = (
    "7天总销量", "28天总销量", "42天总销量",
    "仓库7天总销量", "仓库28天总销量", "仓库42天总销量",
    "仓库库存量", "采购在途量",
)
REQUIRED_HEADERS = IDENTITY_HEADERS + QUANTITY_HEADERS
UNSHIPPED_HEADERS = ("分仓调拨未发货量", "仓库总未发货量")
MAX_REPORTED_ISSUES = 100


def headers_for(sheet) -> dict[str, int]:
    headers: dict[str, int] = {}
    for cell in next(sheet.iter_rows(min_row=1, max_row=1), ()):
        if cell.value is None:
            continue
        header = str(cell.value).strip()
        if header in headers:
            raise ValueError(f"工作表 {sheet.title!r} 第1行表头重复: {header}")
        headers[header] = cell.column
    return headers


def require_headers(sheet) -> dict[str, int]:
    headers = headers_for(sheet)
    missing = [name for name in REQUIRED_HEADERS if name not in headers]
    if missing:
        raise ValueError(f"工作表 {sheet.title!r} 缺少字段: {'、'.join(missing)}")
    if not any(name in headers for name in UNSHIPPED_HEADERS):
        raise ValueError(
            f"工作表 {sheet.title!r} 缺少未发货字段: {' 或 '.join(UNSHIPPED_HEADERS)}"
        )
    return headers


def select_sheet(workbook, requested: str | None):
    if requested is not None:
        if requested not in workbook.sheetnames:
            raise ValueError(f"工作表不存在: {requested!r}; 可用表: {workbook.sheetnames}")
        sheet = workbook[requested]
        return sheet, require_headers(sheet)
    candidates = []
    diagnostics = []
    for sheet in workbook:
        try:
            candidates.append((sheet, require_headers(sheet)))
        except ValueError as error:
            diagnostics.append(str(error))
    if not candidates:
        raise ValueError("未找到马帮库存 SKU 数据表: " + "; ".join(diagnostics))
    if len(candidates) > 1:
        names = [sheet.title for sheet, _ in candidates]
        raise ValueError(f"多张工作表符合要求，请用 --sheet 指定: {names}")
    return candidates[0]


def read_value(cell, cached_cell, location: str):
    if cell.data_type == "e":
        raise ValueError(f"{location} 单元格错误: {cell.value}")
    if cell.data_type != "f":
        return cell.value
    if cached_cell.value is None:
        raise ValueError(f"{location} 公式没有缓存结果: {cell.value}")
    if cached_cell.data_type == "e":
        raise ValueError(f"{location} 公式结果错误: {cached_cell.value}")
    return cached_cell.value


def quantity(value, location: str) -> int | float:
    if value is None or isinstance(value, bool) or not str(value).strip():
        raise ValueError(f"{location} 数量为空或类型无效: {value!r}")
    try:
        number = Decimal(str(value).strip())
    except InvalidOperation as error:
        raise ValueError(f"{location} 数量不是有效数字: {value!r}") from error
    if not number.is_finite():
        raise ValueError(f"{location} 数量不是有限数字: {value!r}")
    if number == number.to_integral_value():
        return int(number)
    converted = float(number)
    if not math.isfinite(converted) or Decimal(str(converted)) != number:
        raise ValueError(f"{location} 数量无法无损转换为 JSON 数字: {value!r}")
    return converted


def inspect_export(path: Path, sheet_name: str | None = None) -> dict:
    path = path.expanduser().resolve()
    if path.suffix.lower() != ".xlsx":
        raise ValueError(f"输入必须是 .xlsx 文件: {path}")
    source = load_workbook(path, data_only=False, read_only=True)
    cached = None
    try:
        sheet, headers = select_sheet(source, sheet_name)
        cached = load_workbook(path, data_only=True, read_only=True)
        cached_sheet = cached[sheet.title]
        actual_unshipped = [name for name in UNSHIPPED_HEADERS if name in headers]
        numeric_headers = QUANTITY_HEADERS + tuple(actual_unshipped)
        fields = IDENTITY_HEADERS + numeric_headers
        records = []
        issues = []
        keys = defaultdict(list)
        source_row_count = 0
        formula_count = 0
        source_rows = sheet.iter_rows(min_row=2)
        cached_rows = cached_sheet.iter_rows(min_row=2)
        for row_number, (row, cached_row) in enumerate(zip(source_rows, cached_rows), 2):
            if not any(cell.value is not None for cell in row):
                continue
            source_row_count += 1
            values = {}
            for name in fields:
                index = headers[name] - 1
                cell = row[index]
                cached_cell = cached_row[index]
                formula_count += cell.data_type == "f"
                try:
                    coordinate = f"{get_column_letter(index + 1)}{row_number}"
                    location = f"{sheet.title}!{coordinate} ({name})"
                    value = read_value(cell, cached_cell, location)
                    if name in numeric_headers:
                        values[name] = quantity(value, location)
                    else:
                        if not isinstance(value, str) or not value.strip():
                            raise ValueError(f"{location} 必须是非空文本: {value!r}")
                        values[name] = value.strip()
                except ValueError as error:
                    issues.append({"row": row_number, "column": name, "message": str(error)})
            # Identity checks cover source rows even when another field is invalid.
            if "库存SKU" in values and "仓库名称" in values:
                keys[(values["库存SKU"], values["仓库名称"])].append(row_number)
            if len(values) == len(fields):
                records.append({"source_row": row_number, "values": values})
        for (sku, warehouse), rows in keys.items():
            if len(rows) > 1:
                issues.append({
                    "sku": sku,
                    "warehouse": warehouse,
                    "rows": rows,
                    "message": f"库存 SKU {sku!r} 在仓库 {warehouse!r} 重复，源行: {rows}",
                })
        if source_row_count == 0:
            issues.append({"message": f"工作表 {sheet.title!r} 没有数据行"})
        valid = not issues
        return {
            "ok": valid,
            "data": {
                "valid": valid,
                "source_xlsx": str(path),
                "sheet": sheet.title,
                "headers": list(headers),
                "quantity_fields": list(numeric_headers),
                "unshipped_fields": actual_unshipped,
                "source_row_count": source_row_count,
                "parsed_row_count": len(records),
                "sku_count": len({record["values"]["库存SKU"] for record in records}),
                "warehouses": dict(Counter(record["values"]["仓库名称"] for record in records)),
                "formula_count": formula_count,
                "records": records,
                "issues": issues[:MAX_REPORTED_ISSUES],
                "issue_count": len(issues),
                "issues_truncated": len(issues) > MAX_REPORTED_ISSUES,
            },
        }
    finally:
        source.close()
        if cached is not None:
            cached.close()
