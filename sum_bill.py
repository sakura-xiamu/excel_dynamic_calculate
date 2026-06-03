#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
账单 CSV / Excel 筛选求和工具。

按指定表头列的值筛选行（支持多列且、单列多值或），对另一列数值求和。
"""

from __future__ import annotations

import argparse
import csv
import glob
import sys
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

DECIMAL_PLACES = 5
SUPPORTED_EXTENSIONS = {".csv", ".xlsx", ".xls"}


def fmt_amount(value: Decimal) -> str:
    """格式化为固定 5 位小数。"""
    q = Decimal("0.1") ** DECIMAL_PLACES
    return format(value.quantize(q, rounding=ROUND_HALF_UP), "f")


def clean_cell(value: str) -> str:
    """清理腾讯云账单字段中的制表符、引号与首尾空白。"""
    if value is None:
        return ""
    return str(value).strip().strip('"').strip("\t").strip()


def to_decimal(value: str) -> Decimal:
    text = clean_cell(value)
    if not text or text == "-":
        return Decimal("0")
    try:
        return Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"无法解析为数字: {value!r}") from exc


def cell_value_to_str(value: object) -> str:
    """将 Excel 单元格值转为字符串。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value == int(value):
            return str(int(value))
        return format(value, "f").rstrip("0").rstrip(".") or "0"
    return str(value)


def row_from_cells(headers: list[str], cells: list[object]) -> dict[str, str]:
    row: dict[str, str] = {}
    for i, header in enumerate(headers):
        if not header:
            continue
        val = cells[i] if i < len(cells) else ""
        row[header] = clean_cell(cell_value_to_str(val))
    return row


def read_csv_rows(path: Path) -> tuple[list[str], list[dict[str, str]]]:
    rows: list[dict[str, str]] = []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            raise ValueError(f"文件无表头: {path}")
        headers = [clean_cell(h) for h in reader.fieldnames]
        for raw in reader:
            row = {
                clean_cell(k): clean_cell(v)
                for k, v in raw.items()
                if k is not None
            }
            rows.append(row)
    return headers, rows


def read_xlsx_rows(path: Path) -> tuple[list[str], list[dict[str, str]]]:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise ImportError("读取 xlsx 需要安装 openpyxl: pip install openpyxl") from exc

    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        row_iter = ws.iter_rows(values_only=True)
        try:
            header_cells = next(row_iter)
        except StopIteration:
            raise ValueError(f"文件无表头: {path}") from None

        headers = [clean_cell(cell_value_to_str(c)) for c in header_cells]
        headers = [h for h in headers if h]
        if not headers:
            raise ValueError(f"文件无表头: {path}")

        rows: list[dict[str, str]] = []
        for cells in row_iter:
            if cells is None or not any(c is not None and str(c).strip() for c in cells):
                continue
            rows.append(row_from_cells(headers, list(cells)))
        return headers, rows
    finally:
        wb.close()


def read_xls_rows(path: Path) -> tuple[list[str], list[dict[str, str]]]:
    try:
        import xlrd
    except ImportError as exc:
        raise ImportError("读取 xls 需要安装 xlrd: pip install xlrd") from exc

    book = xlrd.open_workbook(path)
    sheet = book.sheet_by_index(0)
    if sheet.nrows < 1:
        raise ValueError(f"文件无表头: {path}")

    headers = [
        clean_cell(cell_value_to_str(sheet.cell_value(0, col)))
        for col in range(sheet.ncols)
    ]
    headers = [h for h in headers if h]
    if not headers:
        raise ValueError(f"文件无表头: {path}")

    rows: list[dict[str, str]] = []
    for row_idx in range(1, sheet.nrows):
        cells = [sheet.cell_value(row_idx, col) for col in range(sheet.ncols)]
        if not any(str(c).strip() for c in cells):
            continue
        rows.append(row_from_cells(headers, cells))
    return headers, rows


def read_bill_rows(path: Path) -> tuple[list[str], list[dict[str, str]]]:
    ext = path.suffix.lower()
    if ext == ".csv":
        return read_csv_rows(path)
    if ext == ".xlsx":
        return read_xlsx_rows(path)
    if ext == ".xls":
        return read_xls_rows(path)
    supported = ", ".join(sorted(SUPPORTED_EXTENSIONS))
    raise ValueError(f"不支持的文件格式: {ext}，支持: {supported}")


def is_supported_file(path: Path) -> bool:
    return path.suffix.lower() in SUPPORTED_EXTENSIONS


def resolve_column(headers: list[str], name: str) -> str:
    if name in headers:
        return name
    matches = [h for h in headers if name in h or h in name]
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        raise ValueError(f"表头 '{name}' 不唯一，匹配到: {matches}")
    raise ValueError(f"未找到表头 '{name}'。可用表头:\n  " + "\n  ".join(headers))


def collect_files(patterns: list[str]) -> list[Path]:
    files: list[Path] = []
    for pattern in patterns:
        p = Path(pattern)
        if p.is_file():
            files.append(p.resolve())
            continue
        matched = sorted(glob.glob(pattern, recursive=True))
        if not matched:
            raise FileNotFoundError(f"未找到文件或匹配项: {pattern}")
        for m in matched:
            mp = Path(m)
            if mp.is_file() and is_supported_file(mp):
                files.append(mp.resolve())
    # 去重并保持顺序
    seen: set[Path] = set()
    unique: list[Path] = []
    for f in files:
        if f not in seen:
            seen.add(f)
            unique.append(f)
    return unique


# (用户输入的列名, 允许的值集合)；多组条件之间为且，同列多值为或
FilterSpec = list[tuple[str, set[str]]]


def row_matches(row: dict[str, str], resolved: list[tuple[str, set[str]]]) -> bool:
    return all(row.get(col, "") in values for col, values in resolved)


def compute_sum(
    files: list[Path],
    filters: FilterSpec,
    sum_col: str,
) -> dict:
    """执行筛选求和，返回结构化结果供 CLI / Web 使用。"""
    total = Decimal("0")
    matched_rows = 0
    breakdown: list[dict] = []

    for path in files:
        headers, rows = read_bill_rows(path)
        resolved = [
            (resolve_column(headers, col), values)
            for col, values in filters
        ]
        s_col = resolve_column(headers, sum_col)

        file_sum = Decimal("0")
        file_matched = 0

        for row in rows:
            if not row_matches(row, resolved):
                continue
            amount = to_decimal(row.get(s_col, "0"))
            total += amount
            file_sum += amount
            file_matched += 1

        breakdown.append({
            "file": path.name,
            "matched_rows": file_matched,
            "subtotal": fmt_amount(file_sum),
        })
        matched_rows += file_matched

    return {
        "filters": [
            {"column": col, "values": sorted(values)}
            for col, values in filters
        ],
        "sum_column": sum_col,
        "file_count": len(files),
        "matched_rows": matched_rows,
        "total": fmt_amount(total),
        "breakdown": breakdown,
    }


def sum_filtered(
    files: list[Path],
    filters: FilterSpec,
    sum_col: str,
    *,
    show_breakdown: bool = False,
) -> None:
    result = compute_sum(files, filters, sum_col)

    if show_breakdown:
        for item in result["breakdown"]:
            if item["matched_rows"] > 0:
                print(
                    f"[{item['file']}] 匹配 {item['matched_rows']} 行, "
                    f"小计 {item['subtotal']}"
                )

    print()
    print("=" * 50)
    for f in result["filters"]:
        print(f"筛选: {f['column']} = {', '.join(f['values'])}")
    print(f"求和列: {result['sum_column']}")
    print(f"文件数: {result['file_count']}")
    print(f"匹配行数: {result['matched_rows']}")
    print(f"合计: {result['total']}")
    print("=" * 50)


def list_csv_files(directory: Path) -> list[str]:
    return sorted(p.name for p in directory.glob("*.csv") if p.is_file())


def get_headers(files: list[Path]) -> list[str]:
    headers: list[str] = []
    seen: set[str] = set()
    for path in files:
        h, _ = read_bill_rows(path)
        for name in h:
            if name not in seen:
                seen.add(name)
                headers.append(name)
    return headers


def get_column_values(files: list[Path], column: str, limit: int = 300) -> list[str]:
    values: list[str] = []
    seen: set[str] = set()
    for path in files:
        headers, rows = read_bill_rows(path)
        col = resolve_column(headers, column)
        for row in rows:
            val = row.get(col, "")
            if val and val not in seen:
                seen.add(val)
                values.append(val)
                if len(values) >= limit:
                    return sorted(values)
    return sorted(values)


def list_headers(files: list[Path]) -> None:
    for path in files:
        headers, _ = read_bill_rows(path)
        print(f"\n{path.name}:")
        for i, h in enumerate(headers, 1):
            print(f"  {i:2}. {h}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="按表头筛选账单 CSV/Excel 并对指定列求和",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  # 查看表头
  python sum_bill.py -i "*.csv" --list-headers

  # 产品名称=人脸识别 时，对「现金支付(元)」求和
  python sum_bill.py -i "*.csv" -f 产品名称 -v 人脸识别 -s "现金支付(元)"

  # 多个筛选值（逗号分隔）
  python sum_bill.py -i "*.csv" -f 产品名称 -v "人脸识别,云直播CSS" -s "优惠后总价(元)"

  # 多个 -v 参数
  python sum_bill.py -i "202507*.csv" -f 产品名称 -v 人脸识别 -v 云直播CSS -s "现金支付(元)" --breakdown

  # 多列同时筛选（且关系）
  python sum_bill.py -i "*.csv" -F 产品名称=实时音视频 -F 子产品名称=录制 -F 组件名称=录制-标清 -s "现金支付(元)"
        """,
    )
    parser.add_argument(
        "-F", "--filter",
        action="append",
        default=[],
        metavar="列名=值",
        help="筛选条件，格式 列名=值，可多次指定；多列之间为且，同列多次为或",
    )
    parser.add_argument(
        "-i", "--input",
        nargs="+",
        required=True,
        help="CSV/Excel 文件路径或 glob 模式，可多个",
    )
    parser.add_argument(
        "-f", "--filter-column",
        help="用于筛选的表头列名",
    )
    parser.add_argument(
        "-v", "--filter-value",
        action="append",
        default=[],
        help="筛选值，可多次指定；单个参数内可用英文逗号分隔多个值",
    )
    parser.add_argument(
        "-s", "--sum-column",
        help="要求和的数值列表头",
    )
    parser.add_argument(
        "--list-headers",
        action="store_true",
        help="仅列出 CSV 表头后退出",
    )
    parser.add_argument(
        "--breakdown",
        action="store_true",
        help="按文件、按筛选值输出明细",
    )
    return parser


def parse_filter_values(args_values: list[str]) -> list[str]:
    result: list[str] = []
    for item in args_values:
        for part in item.split(","):
            part = part.strip()
            if part:
                result.append(part)
    return result


def build_filter_spec(
    filter_specs: list[str],
    filter_column: str | None,
    filter_values: list[str],
) -> FilterSpec:
    """从 -F 或 -f/-v 构建筛选条件。"""
    if filter_specs:
        grouped: dict[str, set[str]] = {}
        for spec in filter_specs:
            if "=" not in spec:
                raise ValueError(f"筛选条件格式应为 列名=值: {spec!r}")
            col, val = spec.split("=", 1)
            col, val = col.strip(), clean_cell(val)
            if not col or not val:
                raise ValueError(f"筛选条件格式应为 列名=值: {spec!r}")
            grouped.setdefault(col, set()).add(val)
        return list(grouped.items())

    if not filter_column:
        raise ValueError("请指定筛选条件：使用 -F 列名=值，或 -f 与 -v")

    values = parse_filter_values(filter_values)
    if not values:
        raise ValueError("请至少指定一个筛选值 -v/--filter-value")

    return [(filter_column, {clean_cell(v) for v in values})]


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    try:
        files = collect_files(args.input)
    except (FileNotFoundError, ValueError) as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 1

    if not files:
        print("错误: 未找到任何支持的账单文件（csv/xlsx/xls）", file=sys.stderr)
        return 1

    if args.list_headers:
        list_headers(files)
        return 0

    if not args.sum_column:
        parser.error("求和模式需要指定 -s/--sum-column")

    if not args.filter and not args.filter_column:
        parser.error("请指定筛选条件：-F 列名=值，或 -f 与 -v")

    try:
        filters = build_filter_spec(
            args.filter,
            args.filter_column,
            args.filter_value,
        )
        sum_filtered(
            files,
            filters,
            args.sum_column,
            show_breakdown=args.breakdown,
        )
    except (ValueError, KeyError) as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(main())
