from openpyxl import load_workbook

# ====== 配置区 ======
input_file = "2026年2月统计运费原表.xlsx"
output_file = "2026年2月统计运费原表.xlsx"

standard_sheet_name = "运费标准"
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
if standard_sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{standard_sheet_name}")

if target_sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{target_sheet_name}")

standard_ws = wb[standard_sheet_name]
target_ws = wb[target_sheet_name]

# ====== 读取“运费标准表”表头 ======
standard_headers = get_headers(standard_ws)

if "省区" not in standard_headers:
    raise Exception("运费标准表页签中未找到“省区”列")

if "标准" not in standard_headers:
    raise Exception("运费标准表页签中未找到“标准”列")

standard_region_col = standard_headers["省区"]
standard_value_col = standard_headers["标准"]

# ====== 建立 省区 -> 标准 映射 ======
region_standard_map = {}

for row in range(2, standard_ws.max_row + 1):
    region = standard_ws.cell(row=row, column=standard_region_col).value
    standard_value = standard_ws.cell(row=row, column=standard_value_col).value

    if region is None or standard_value is None:
        continue

    region = str(region).strip()

    if region != "":
        region_standard_map[region] = standard_value

# ====== 读取 sheet1 表头 ======
target_headers = get_headers(target_ws)

if "省区" not in target_headers:
    raise Exception("sheet1 页签中未找到“省区”列")

target_region_col = target_headers["省区"]

# ====== 查找或新增“标准”列 ======
if "标准" in target_headers:
    target_standard_col = target_headers["标准"]
else:
    target_standard_col = target_ws.max_column + 1
    target_ws.cell(row=1, column=target_standard_col, value="标准")

# ====== 根据省区回填标准 ======
for row in range(2, target_ws.max_row + 1):
    region = target_ws.cell(row=row, column=target_region_col).value

    if region is None:
        continue

    region = str(region).strip()

    if region in region_standard_map:
        target_ws.cell(row=row, column=target_standard_col, value=region_standard_map[region])

# ====== 保存文件 ======
wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")