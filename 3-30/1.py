from openpyxl import load_workbook

input_file = r"添加宏-3月31日提供2026年04月活动用宏说明.xlsm"
output_file = r"添加宏-3月31日提供2026年04月活动用宏说明.xlsm"

employee_sheet_name = "员工"
origin_sheet_name = "原表"

origin_salesman_header = "业务/营业员"
employee_salesman_header = "业务员"
employee_province_header = "所属省份"
origin_province_header = "所属省份"


def get_headers(ws):
    headers = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(row=1, column=col).value
        if value is not None:
            headers[str(value).strip()] = col
    return headers


def normalize_text(value):
    if value is None:
        return ""
    return str(value).strip()


wb = load_workbook(input_file, keep_vba=True)

if employee_sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{employee_sheet_name}")

if origin_sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{origin_sheet_name}")

employee_ws = wb[employee_sheet_name]
origin_ws = wb[origin_sheet_name]

employee_headers = get_headers(employee_ws)

if employee_salesman_header not in employee_headers:
    raise Exception(f"员工页签中未找到“{employee_salesman_header}”列")

if employee_province_header not in employee_headers:
    raise Exception(f"员工页签中未找到“{employee_province_header}”列")

employee_salesman_col = employee_headers[employee_salesman_header]
employee_province_col = employee_headers[employee_province_header]

salesman_province_map = {}

for row in range(2, employee_ws.max_row + 1):
    salesman = normalize_text(employee_ws.cell(row=row, column=employee_salesman_col).value)
    province = normalize_text(employee_ws.cell(row=row, column=employee_province_col).value)
    if salesman:
        salesman_province_map[salesman] = province

origin_headers = get_headers(origin_ws)

if origin_salesman_header not in origin_headers:
    raise Exception(f"原表页签中未找到“{origin_salesman_header}”列")

origin_salesman_col = origin_headers[origin_salesman_header]

if origin_province_header in origin_headers:
    origin_province_col = origin_headers[origin_province_header]
else:
    origin_province_col = origin_ws.max_column + 1
    origin_ws.cell(row=1, column=origin_province_col, value=origin_province_header)

for row in range(2, origin_ws.max_row + 1):
    salesman = normalize_text(origin_ws.cell(row=row, column=origin_salesman_col).value)
    if not salesman:
        continue
    province = salesman_province_map.get(salesman, "")
    if province != "":
        origin_ws.cell(row=row, column=origin_province_col, value=province)

wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")
