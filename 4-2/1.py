import argparse
import re
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Iterable, List, Tuple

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


def _get_province_mapping_from_existing_sheet(
    wb_values: "openpyxl.Workbook",
    sheet_name: str,
) -> Dict[str, str]:
    if sheet_name not in wb_values.sheetnames:
        return {}
    ws = wb_values[sheet_name]
    try:
        header_row, cols = _find_header_row_and_cols(ws, ["省份", "业务/营业员"], scan_rows=10)
    except ValueError:
        return {}
    province_col = cols[_norm_header("省份")]
    person_col = cols[_norm_header("业务/营业员")]
    mapping: Dict[str, str] = {}
    for r in range(header_row + 1, ws.max_row + 1):
        person = ws.cell(r, person_col).value
        if person is None:
            continue
        person = str(person).strip()
        if not person:
            continue
        province = ws.cell(r, province_col).value
        province_text = "" if province is None else str(province).strip()
        if province_text and person not in mapping:
            mapping[person] = province_text
    return mapping


@dataclass
class SummaryRow:
    province: str
    person: str
    total_sales: float
    invoice_amount: float

    @property
    def ratio(self) -> float:
        if self.total_sales == 0:
            return 0.0
        return self.invoice_amount / self.total_sales


def build_invoice_ratio_sheet(
    workbook_path: Path,
    source_sheet_name: str = "总部税金明细",
    output_sheet_name: str = "开发票占比",
) -> Path:
    wb_values = openpyxl.load_workbook(workbook_path, keep_vba=True, data_only=True)
    wb = openpyxl.load_workbook(workbook_path, keep_vba=True, data_only=False)

    if source_sheet_name not in wb_values.sheetnames:
        raise ValueError(f"未找到输入页签：{source_sheet_name}")

    ws_values = wb_values[source_sheet_name]
    header_row, cols = _find_header_row_and_cols(
        ws_values,
        ["业务/营业员", "调整后金额", "开发票底价合计"],
        scan_rows=30,
    )

    col_person = cols[_norm_header("业务/营业员")]
    col_total_sales = cols[_norm_header("调整后金额")]
    col_invoice_amount = cols[_norm_header("开发票底价合计")]

    province_by_person = _get_province_mapping_from_existing_sheet(wb_values, output_sheet_name)

    sums_total_sales: Dict[str, float] = defaultdict(float)
    sums_invoice: Dict[str, float] = defaultdict(float)

    for r in range(header_row + 1, ws_values.max_row + 1):
        person = ws_values.cell(r, col_person).value
        if person is None:
            continue
        person_text = str(person).strip()
        if not person_text:
            continue
        sums_total_sales[person_text] += _to_float(ws_values.cell(r, col_total_sales).value)
        sums_invoice[person_text] += _to_float(ws_values.cell(r, col_invoice_amount).value)

    rows: List[SummaryRow] = []
    for person, total_sales in sums_total_sales.items():
        province = province_by_person.get(person, "")
        rows.append(
            SummaryRow(
                province=province,
                person=person,
                total_sales=round(total_sales, 6),
                invoice_amount=round(sums_invoice.get(person, 0.0), 6),
            )
        )

    rows.sort(key=lambda x: (x.province, x.person))

    if output_sheet_name in wb.sheetnames:
        ws_out_old = wb[output_sheet_name]
        wb.remove(ws_out_old)
    ws_out = wb.create_sheet(output_sheet_name)

    headers = ["省份", "业务/营业员", "总销售额（含赠品）", "开发票金额", "开发票占比"]
    ws_out.append(headers)
    for idx, row in enumerate(rows, start=2):
        ws_out.cell(idx, 1).value = row.province
        ws_out.cell(idx, 2).value = row.person
        ws_out.cell(idx, 3).value = row.total_sales
        ws_out.cell(idx, 4).value = row.invoice_amount
        ws_out.cell(idx, 5).value = row.ratio

    ws_out.freeze_panes = "A2"
    ws_out.column_dimensions["A"].width = 10
    ws_out.column_dimensions["B"].width = 14
    ws_out.column_dimensions["C"].width = 20
    ws_out.column_dimensions["D"].width = 14
    ws_out.column_dimensions["E"].width = 12

    for r in range(2, ws_out.max_row + 1):
        ws_out.cell(r, 3).number_format = "#,##0.00"
        ws_out.cell(r, 4).number_format = "#,##0.00"
        ws_out.cell(r, 5).number_format = "0.00%"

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

    workbook_path = Path(args.file).resolve()
    saved_path = build_invoice_ratio_sheet(workbook_path)
    print(str(saved_path))


if __name__ == "__main__":
    main()
