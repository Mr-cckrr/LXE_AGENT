"""Verify a purchase export against its request and calculate the stock balance."""

from __future__ import annotations

import argparse
from collections import Counter
from decimal import Decimal
import json
from pathlib import Path
import sys

from read_mabang_export import inspect_export, quantity


STOCK = "仓库库存量"
INCOMING = "采购在途量"
UNSHIPPED = "仓库总未发货量"
BALANCE = "库存复算量"
FORMULA = f"{STOCK} + {INCOMING} - {UNSHIPPED}"


def sku_key(value: str) -> str:
    return "".join(value.split())


def reconcile_stock(sku_file: Path, input_paths: list[Path], warehouse: str) -> dict:
    requested = [sku_key(line) for line in sku_file.read_text(encoding="utf-8-sig").splitlines() if line.strip()]
    if not requested or len(set(requested)) != len(requested):
        raise ValueError(f"导出请求中的 SKU 清单为空或包含重复项: {sku_file}")

    records = []
    for path in input_paths:
        result = inspect_export(path)
        data = result["data"]
        if not result["ok"]:
            details = "；".join(issue["message"] for issue in data["issues"][:5])
            raise ValueError(f"{path} 有 {data['issue_count']} 条数据异常: {details}")
        if data["unshipped_fields"] != [UNSHIPPED]:
            raise ValueError(f"{path} 要求未发货字段为 {UNSHIPPED}，实际为 {data['unshipped_fields']}")
        records.extend({"source_xlsx": data["source_xlsx"], **record} for record in data["records"])

    counted = Counter(sku_key(record["values"]["库存SKU"]) for record in records)
    expected = set(requested)
    missing = sorted(expected - counted.keys())
    extra = sorted(counted.keys() - expected)
    duplicates = sorted(sku for sku, count in counted.items() if count > 1)
    warehouses = sorted({record["values"]["仓库名称"] for record in records})
    if missing or extra or duplicates or warehouses != [warehouse]:
        raise ValueError(f"缺少 SKU={missing}，额外 SKU={extra}，重复 SKU={duplicates}，实际仓库={warehouses}，预期仓库={warehouse}")

    for record in records:
        values = record["values"]
        balance = Decimal(str(values[STOCK])) + Decimal(str(values[INCOMING])) - Decimal(str(values[UNSHIPPED]))
        values[BALANCE] = quantity(balance, f"{record['source_xlsx']} 第 {record['source_row']} 行 {BALANCE}")
    return {"warehouse": warehouse, "sku_count": len(counted), "formula": FORMULA, "records": records}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sku-file", required=True, type=Path)
    parser.add_argument("--input-xlsx", required=True, nargs="+", type=Path)
    parser.add_argument("--warehouse", required=True)
    parser.add_argument("--output-json", required=True, type=Path)
    args = parser.parse_args()
    try:
        report = reconcile_stock(args.sku_file, args.input_xlsx, args.warehouse)
        output = args.output_json.expanduser().resolve()
        if output.is_relative_to(Path(__file__).resolve().parent.parent):
            raise ValueError("库存复算结果应保存到本次产物目录")
        rendered = json.dumps(report, ensure_ascii=False, allow_nan=False, indent=2)
        with output.open("x", encoding="utf-8") as handle:
            handle.write(rendered + "\n")
        print(json.dumps({"ok": True, "sku_count": report["sku_count"], "report_path": str(output)}, ensure_ascii=False))
    except Exception as error:
        print(json.dumps({"ok": False, "error": {"type": type(error).__name__, "message": str(error)}}, ensure_ascii=False))
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
