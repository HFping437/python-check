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


# ====== 读取工作簿 ======
wb = load_workbook(input_file)

if sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{sheet_name}")

ws = wb[sheet_name]

# ====== 获取表头 ======
headers = get_headers(ws)

# 优先按表头找“银行”列；找不到就默认用 X 列（第24列）
if "银行" in headers:
    bank_col = headers["银行"]
else:
    bank_col = 24

# ====== 查找或新增“达标情况”列 ======
if "达标情况" in headers:
    status_col = headers["达标情况"]
else:
    status_col = ws.max_column + 1
    ws.cell(row=1, column=status_col, value="达标情况")

# ====== 按规则填写“达标情况” ======
for row in range(2, ws.max_row + 1):
    bank_value = ws.cell(row=row, column=bank_col).value

    if bank_value is None:
        continue

    bank_text = str(bank_value).strip()

    if bank_text in ["原返", "合件"]:
        ws.cell(row=row, column=status_col, value="不达标")

# ====== 保存文件 ======
wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")