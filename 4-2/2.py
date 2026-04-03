import argparse
import re
from pathlib import Path
from typing import Any, Dict, Iterable, Tuple

import openpyxl


def _norm_header(value: Any) -> str:
    if value is None:
        return ""
    text = str(value)
    text = text.replace("\u3000", " ")
    text = re.sub(r"\s+", "", text)
    return text.strip()


def _to_float(value: Any) -> float:
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text or text in {"-", "--"}:
        return 0.0
    if text.endswith("%"):
        try:
            return float(text[:-1].strip()) / 100.0
        except ValueError:
            return 0.0
    text = text.replace(",", "")
    text = re.sub(r"[^\d\.\-]", "", text)
    try:
        return float(text)
    except ValueError:
        return 0.0


def _find_header_row_and_cols(
    ws: "openpyxl.worksheet.worksheet.Worksheet",
    required_headers: Iterable[str],
    scan_rows: int = 30,
) -> Tuple[int, Dict[str, int]]:
    required = [_norm_header(h) for h in required_headers]
    for row in range(1, min(ws.max_row, scan_rows) + 1):
        cols: Dict[str, int] = {}
        for col in range(1, ws.max_column + 1):
            key = _norm_header(ws.cell(row=row, column=col).value)
            if key:
                cols[key] = col
        if all(h in cols for h in required):
            return row, cols
    raise ValueError(f"未在前 {scan_rows} 行找到表头：{', '.join(required)}")


def _ensure_col(ws, header_row: int, cols: Dict[str, int], header_name: str) -> int:
    key = _norm_header(header_name)
    if key in cols:
        col = cols[key]
        ws.cell(row=header_row, column=col).value = header_name
        return col
    new_col = ws.max_column + 1
    ws.cell(row=header_row, column=new_col).value = header_name
    cols[key] = new_col
    return new_col


def apply_tax_rate(
    workbook_path: Path,
    sheet_name: str = "开发票占比",
) -> Path:
    wb_values = openpyxl.load_workbook(workbook_path, keep_vba=True, data_only=True)
    wb = openpyxl.load_workbook(workbook_path, keep_vba=True, data_only=False)

    if sheet_name not in wb.sheetnames:
        raise ValueError(f"未找到输入页签：{sheet_name}")

    ws = wb[sheet_name]
    ws_values = wb_values[sheet_name]

    header_row, cols = _find_header_row_and_cols(ws_values, ["开发票占比"], scan_rows=20)

    col_ratio = cols[_norm_header("开发票占比")]
    col_sales = cols.get(_norm_header("总销售额（含赠品）"))
    col_invoice = cols.get(_norm_header("开发票金额"))

    col_tax = _ensure_col(ws, header_row, cols, "业务应承担税点")

    for r in range(header_row + 1, ws_values.max_row + 1):
        ratio = _to_float(ws_values.cell(r, col_ratio).value)
        sales = _to_float(ws_values.cell(r, col_sales).value) if col_sales else 0.0
        invoice = _to_float(ws_values.cell(r, col_invoice).value) if col_invoice else 0.0

        if invoice <= 0:
            tax = 0.15
        elif sales <= 0:
            tax = 0.13
        else:
            if ratio <= 0:
                ratio = invoice / sales
            tax = 0.13 if ratio >= 0.5 else 0.15

        cell = ws.cell(r, col_tax)
        cell.value = tax
        cell.number_format = "0.00%"

    try:
        wb.save(workbook_path)
        return workbook_path
    except PermissionError:
        alt_path = workbook_path.with_name(f"{workbook_path.stem}_已生成{workbook_path.suffix}")
        wb.save(alt_path)
        return alt_path


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--file",
        default=str(Path(__file__).with_name("核算业务承担发票税点.xlsm")),
        help="xlsm 文件路径",
    )
    args = parser.parse_args()
    saved_path = apply_tax_rate(Path(args.file).resolve())
    print(str(saved_path))


if __name__ == "__main__":
    main()
