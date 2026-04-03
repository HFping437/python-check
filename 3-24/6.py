from openpyxl import load_workbook

# ====== 配置区 ======
input_file = "2026年2月统计运费原表.xlsx"
output_file = "2026年2月统计运费原表.xlsx"
sheet_name = "Sheet1"   # 如果你的页签不是 Sheet1，请改这里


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
        return 0
    try:
        return float(value)
    except:
        try:
            return float(str(value).replace(",", "").strip())
        except:
            return 0


# ====== 读取工作簿 ======
wb = load_workbook(input_file)

if sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{sheet_name}")

ws = wb[sheet_name]

# ====== 获取表头 ======
headers = get_headers(ws)

required_cols = ["货号", "地县总", "地总价合计", "县总价合计", "结款方式"]
for col_name in required_cols:
    if col_name not in headers:
        raise Exception(f"未找到必要列：{col_name}")

item_col = headers["货号"]
type_col = headers["地县总"]
land_price_col = headers["地总价合计"]
county_price_col = headers["县总价合计"]
pay_type_col = headers["结款方式"]

# ====== 查找或新增“地总计”列 ======
if "地总计" in headers:
    land_total_col = headers["地总计"]
else:
    land_total_col = ws.max_column + 1
    ws.cell(row=1, column=land_total_col, value="地总计")
    headers["地总计"] = land_total_col

# ====== 查找或新增“县总计”列 ======
if "县总计" in headers:
    county_total_col = headers["县总计"]
else:
    county_total_col = ws.max_column + 1
    # 注意：如果刚新增过“地总计”，max_column 不一定实时变，这里直接取 headers 最大列更稳
    county_total_col = max(headers.values()) + 1
    ws.cell(row=1, column=county_total_col, value="县总计")
    headers["县总计"] = county_total_col

# ====== 先按“货号”汇总 ======
# land_sum_map: {货号: 地总价合计之和}
# county_sum_map: {货号: 县总价合计之和}
land_sum_map = {}
county_sum_map = {}

for row in range(2, ws.max_row + 1):
    item_no = ws.cell(row=row, column=item_col).value
    settle_type = ws.cell(row=row, column=pay_type_col).value
    total_type = ws.cell(row=row, column=type_col).value

    if item_no is None:
        continue

    item_no = str(item_no).strip()
    settle_type = "" if settle_type is None else str(settle_type).strip()
    total_type = "" if total_type is None else str(total_type).strip()

    # 结款方式为代销或公司，金额按0计算
    if settle_type in ["代销", "公司"]:
        land_amount = 0
        county_amount = 0
    else:
        land_amount = to_number(ws.cell(row=row, column=land_price_col).value)
        county_amount = to_number(ws.cell(row=row, column=county_price_col).value)

    if item_no not in land_sum_map:
        land_sum_map[item_no] = 0
    if item_no not in county_sum_map:
        county_sum_map[item_no] = 0

    # 按地县总类型分别累计
    if total_type == "A":
        land_sum_map[item_no] += land_amount
    elif total_type == "B":
        county_sum_map[item_no] += county_amount

# ====== 回填到“地总计”/“县总计”列 ======
for row in range(2, ws.max_row + 1):
    item_no = ws.cell(row=row, column=item_col).value
    total_type = ws.cell(row=row, column=type_col).value

    if item_no is None:
        continue

    item_no = str(item_no).strip()
    total_type = "" if total_type is None else str(total_type).strip()

    if total_type == "A":
        ws.cell(row=row, column=land_total_col, value=land_sum_map.get(item_no, 0))
    elif total_type == "B":
        ws.cell(row=row, column=county_total_col, value=county_sum_map.get(item_no, 0))

# ====== 保存文件 ======
wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")