from openpyxl import load_workbook

# ====== 配置区 ======
input_file = "2026年2月统计运费原表.xlsx"
output_file = "2026年2月统计运费原表.xlsx"

record_sheet_name = "人员备案表"
target_sheet_name = "Sheet1"

# ====== 工具函数 ======
def get_headers(ws):
    headers = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(row=1, column=col).value
        if value is not None:
            headers[str(value).strip()] = col
    return headers

# ====== 读取工作簿 ======
wb = load_workbook(input_file)

# ====== 检查页签是否存在 ======
if record_sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{record_sheet_name}")

if target_sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{target_sheet_name}")

record_ws = wb[record_sheet_name]
target_ws = wb[target_sheet_name]

# ====== 读取“人员备案”表头 ======
record_headers = get_headers(record_ws)

if "业务员" not in record_headers:
    raise Exception("人员备案页签中未找到“业务员”列")

if "所属省份" not in record_headers:
    raise Exception("人员备案页签中未找到“所属省份”列")

record_salesman_col = record_headers["业务员"]
record_province_col = record_headers["所属省份"]

# ====== 建立 业务员 -> 所属省份 映射 ======
salesman_province_map = {}

for row in range(2, record_ws.max_row + 1):
    salesman = record_ws.cell(row=row, column=record_salesman_col).value
    province = record_ws.cell(row=row, column=record_province_col).value

    if salesman is None or province is None:
        continue

    salesman = str(salesman).strip()
    province = str(province).strip()

    if salesman != "":
        salesman_province_map[salesman] = province

# ====== 读取 sheet1 表头 ======
target_headers = get_headers(target_ws)

if "业务员" in target_headers:
    target_salesman_col = target_headers["业务员"]
else:
    raise Exception("sheet1 页签中未找到“业务员”列")

# ====== 查找或新增“省区”列 ======
if "省区" in target_headers:
    region_col = target_headers["省区"]
else:
    region_col = target_ws.max_column + 1
    target_ws.cell(row=1, column=region_col, value="省区")

# ====== 根据业务员填写省区 ======
for row in range(2, target_ws.max_row + 1):
    salesman = target_ws.cell(row=row, column=target_salesman_col).value

    if salesman is None:
        continue

    salesman = str(salesman).strip()

    if salesman in salesman_province_map:
        target_ws.cell(row=row, column=region_col, value=salesman_province_map[salesman])

# ====== 保存文件 ======
wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")
