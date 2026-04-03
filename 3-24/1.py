from openpyxl import load_workbook

# ====== 配置区 ======
input_file = "2026年2月统计运费原表.xlsx"
output_file = "2026年2月统计运费原表.xlsx"

# 操作员 与 达标情况 的对应关系
operator_map = {
    "解玲": "06部",
    "李超强": "08部",
    "顺丰代发货": "顺丰代发货",
}

# ====== 读取工作簿 ======
wb = load_workbook(input_file)
ws = wb.active  # 默认处理第一个工作表

# ====== 获取表头 ======
headers = {}
for col in range(1, ws.max_column + 1):
    header_value = ws.cell(row=1, column=col).value
    if header_value is not None:
        headers[str(header_value).strip()] = col

# ====== 查找“操作员”列 ======
if "操作员" in headers:
    operator_col = headers["操作员"]
else:
    # 按你的描述，E列是操作员；如果表头没写“操作员”，则默认使用E列
    operator_col = 5

# ====== 查找或新增“达标情况”列 ======
if "达标情况" in headers:
    status_col = headers["达标情况"]
else:
    status_col = ws.max_column + 1
    ws.cell(row=1, column=status_col, value="达标情况")

# ====== 遍历数据行并填写“达标情况” ======
for row in range(2, ws.max_row + 1):
    operator_value = ws.cell(row=row, column=operator_col).value

    if operator_value is None:
        continue

    operator_value = str(operator_value).strip()

    if operator_value in operator_map:
        ws.cell(row=row, column=status_col, value=operator_map[operator_value])

# ====== 保存文件 ======
wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")