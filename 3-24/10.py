from openpyxl import load_workbook

# ====== 配置区 ======
input_file = "2026年2月统计运费原表.xlsx"
output_file = "2026年2月统计运费原表.xlsx"

data_sheet_name = "Sheet1"          # 主数据页签
standard_sheet_name = "京东2业务承担标准"   # 标准页签


# ====== 工具函数 ======
def get_headers(ws):
    headers = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(row=1, column=col).value
        if value is not None:
            headers[str(value).strip()] = col
    return headers


def to_number(value):
    if value is None or value == "":
        return None
    try:
        return float(value)
    except Exception:
        try:
            return float(str(value).replace(",", "").strip())
        except Exception:
            return None


# ====== 读取工作簿 ======
wb = load_workbook(input_file)

if data_sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{data_sheet_name}")

if standard_sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{standard_sheet_name}")

data_ws = wb[data_sheet_name]
standard_ws = wb[standard_sheet_name]

# ====== 读取主表表头 ======
data_headers = get_headers(data_ws)

required_data_cols = ["货站", "达标情况", "重量合计", "省区"]
for col_name in required_data_cols:
    if col_name not in data_headers:
        raise Exception(f"主表中未找到必要列：{col_name}")

station_col = data_headers["货站"]
status_col = data_headers["达标情况"]
weight_col = data_headers["重量合计"]
region_col = data_headers["省区"]

# ====== 查找或新增“业务承担”列 ======
if "业务承担" in data_headers:
    business_bear_col = data_headers["业务承担"]
else:
    business_bear_col = data_ws.max_column + 1
    data_ws.cell(row=1, column=business_bear_col, value="业务承担")

# ====== 读取标准表表头 ======
standard_headers = get_headers(standard_ws)

if "省区" not in standard_headers:
    raise Exception("标准页签中未找到“省区”列")

if "京东2业务承担" not in standard_headers:
    raise Exception("标准页签中未找到“京东2业务承担”列")

standard_region_col = standard_headers["省区"]
standard_value_col = standard_headers["京东2业务承担"]

# ====== 建立 省区 -> 京东2业务承担 映射 ======
region_value_map = {}

for row in range(2, standard_ws.max_row + 1):
    region = standard_ws.cell(row=row, column=standard_region_col).value
    value = standard_ws.cell(row=row, column=standard_value_col).value

    if region is None or value is None:
        continue

    region = str(region).strip()
    if region != "":
        region_value_map[region] = value

# ====== 按规则回填“业务承担” ======
for row in range(2, data_ws.max_row + 1):
    station = data_ws.cell(row=row, column=station_col).value
    status = data_ws.cell(row=row, column=status_col).value
    weight = data_ws.cell(row=row, column=weight_col).value
    region = data_ws.cell(row=row, column=region_col).value

    station_text = "" if station is None else str(station).strip()
    status_text = "" if status is None else str(status).strip()
    weight_num = to_number(weight)
    region_text = "" if region is None else str(region).strip()

    if (
        station_text == "京东2"
        and status_text == "达标"
        and weight_num is not None
        and weight_num < 2
        and region_text in region_value_map
    ):
        data_ws.cell(row=row, column=business_bear_col, value=region_value_map[region_text])

# ====== 保存文件 ======
wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")