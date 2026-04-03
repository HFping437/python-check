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


def has_amount(value):
    """判断单元格里是否有有效金额"""
    if value is None:
        return False

    text = str(value).strip()
    if text == "":
        return False

    try:
        num = float(text.replace(",", ""))
        return True
    except:
        return False


# ====== 读取工作簿 ======
wb = load_workbook(input_file)

if sheet_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{sheet_name}")

ws = wb[sheet_name]

# ====== 获取表头 ======
headers = get_headers(ws)

required_cols = ["公司承担", "备注4", "回款方式"]
for col_name in required_cols:
    if col_name not in headers:
        raise Exception(f"未找到必要列：{col_name}")

company_col = headers["公司承担"]
remark4_col = headers["备注4"]
payment_col = headers["回款方式"]

# ====== 查找或新增“达标情况”列 ======
if "达标情况" in headers:
    status_col = headers["达标情况"]
else:
    status_col = ws.max_column + 1
    ws.cell(row=1, column=status_col, value="达标情况")

# ====== 按规则填写“达标情况” ======
for row in range(2, ws.max_row + 1):
    company_value = ws.cell(row=row, column=company_col).value
    remark4_value = ws.cell(row=row, column=remark4_col).value
    payment_value = ws.cell(row=row, column=payment_col).value

    company_text = "" if company_value is None else str(company_value).strip()
    payment_text = "" if payment_value is None else str(payment_value).strip()

    if (
        company_text == "运费单收"
        and has_amount(remark4_value)
        and "回" in payment_text
    ):
        ws.cell(row=row, column=status_col, value="达标")

# ====== 保存文件 ======
wb.save(output_file)
print(f"处理完成，文件已保存为：{output_file}")