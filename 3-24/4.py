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

# ====== 检查页签 ======
if record_sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{record_sheet_name}")

if target_sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{target_sheet_name}")

record_ws = wb[record_sheet_name]
target_ws = wb[target_sheet_name]

# ====== 获取“人员备案表”表头 ======
record_headers = get_headers(record_ws)

if "业务员" not in record_headers:
    raise Exception("人员备案表页签中未找到“业务员”列")

if "核算标准" not in record_headers:
    raise Exception("人员备案表页签中未找到“核算标准”列")

record_salesman_col = record_headers["业务员"]
record_standard_col = record_headers["核算标准"]

# ====== 建立 业务员 -> 地县总标记 映射 ======
salesman_flag_map = {}

for row in range(2, record_ws.max_row + 1):
    salesman = record_ws.cell(row=row, column=record_salesman_col).value
    standard = record_ws.cell(row=row, column=record_standard_col).value

    if salesman is None or standard is None:
        continue

    salesman = str(salesman).strip()
    standard = str(standard).strip()

    if salesman == "":
        continue

    flag = None
    if "地总" in standard:
        flag = "A"
    elif "县总" in standard:
        flag = "B"

    if flag is not None:
        salesman_flag_map[salesman] = flag

# ====== 获取 Sheet1 表头 ======
target_headers = get_headers(target_ws)

if "业务员" not in target_headers:
    raise Exception("Sheet1 页签中未找到“业务员”列")

target_salesman_col = target_headers["业务员"]

# ====== 查找或新增“地县总”列 ======
if "地县总" in target_headers:
    region_flag_col = target_headers["地县总"]
else:
    region_flag_col = target_ws.max_column + 1
    target_ws.cell(row=1, column=region_flag_col, value="地县总")

# ====== 回填“地县总” ======
for row in range(2, target_ws.max_row + 1):
    salesman = target_ws.cell(row=row, column=target_salesman_col).value

    if salesman is None:
        continue

    salesman = str(salesman).strip()

    if salesman in salesman_flag_map:
        target_ws.cell(row=row, column=region_flag_col, value=salesman_flag_map[salesman])

# ====== 保存文件 ======
wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")