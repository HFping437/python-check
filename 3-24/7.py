from openpyxl import load_workbook

# ====== 配置区 ======
input_file = "2026年2月统计运费原表.xlsx"
output_file = "2026年2月统计运费原表.xlsx"
sheet_name = "Sheet1"   # 如果实际页签不是 Sheet1，请改这里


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
    except:
        try:
            return float(str(value).replace(",", "").strip())
        except:
            return None


# ====== 读取工作簿 ======
wb = load_workbook(input_file)

if sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{sheet_name}")

ws = wb[sheet_name]

# ====== 获取表头 ======
headers = get_headers(ws)

required_cols = ["地总计", "县总计", "标准"]
for col_name in required_cols:
    if col_name not in headers:
        raise Exception(f"未找到必要列：{col_name}")

land_total_col = headers["地总计"]
county_total_col = headers["县总计"]
standard_col = headers["标准"]

# ====== 查找或新增“达标情况”列 ======
if "达标情况" in headers:
    status_col = headers["达标情况"]
else:
    status_col = ws.max_column + 1
    ws.cell(row=1, column=status_col, value="达标情况")

# ====== 逐行判断达标情况 ======
for row in range(2, ws.max_row + 1):
    land_total = to_number(ws.cell(row=row, column=land_total_col).value)
    county_total = to_number(ws.cell(row=row, column=county_total_col).value)
    standard = to_number(ws.cell(row=row, column=standard_col).value)

    if standard is None:
        continue

    diff = None

    # 优先使用地总计，其次使用县总计
    if land_total is not None:
        diff = land_total - standard
    elif county_total is not None:
        diff = county_total - standard

    if diff is None:
        continue

    if diff > 0:
        ws.cell(row=row, column=status_col, value="达标")
    elif diff < 0:
        ws.cell(row=row, column=status_col, value="不达标")
    else:
        ws.cell(row=row, column=status_col, value="")

# ====== 保存文件 ======
wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")