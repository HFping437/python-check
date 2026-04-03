from openpyxl import load_workbook

# ====== 配置区 ======
input_file = "2026年2月统计运费原表.xlsx"
output_file = "2026年2月统计运费原表.xlsx"

# 业务员 与 达标情况 对应关系
salesman_map = {
    "赫永佳": "招商",
    "董宝辉": "招商",
    "马祥凯": "招商",
    "郑文娜": "招商",
    "闫岩": "招商",
    "秦倩芸": "电销",
    "王玉萍": "专柜",
    "孙海": "公司",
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

# ====== 查找“业务员”列 ======
if "业务员" in headers:
    salesman_col = headers["业务员"]
else:
    # 按你的规则，默认 M 列是业务员
    salesman_col = 13

# ====== 查找或新增“达标情况”列 ======
if "达标情况" in headers:
    status_col = headers["达标情况"]
else:
    status_col = ws.max_column + 1
    ws.cell(row=1, column=status_col, value="达标情况")

# ====== 遍历数据行并填写“达标情况” ======
for row in range(2, ws.max_row + 1):
    salesman_value = ws.cell(row=row, column=salesman_col).value

    if salesman_value is None:
        continue

    salesman_value = str(salesman_value).strip()

    if salesman_value in salesman_map:
        ws.cell(row=row, column=status_col, value=salesman_map[salesman_value])

# ====== 保存文件 ======
wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")