from openpyxl import load_workbook, Workbook
import os

# ====== 配置区 ======
input_file = "添加宏-2026年2月统计运费原表.xlsm"
output_file = "2026年2月统计运费原表_检查结果.xlsx"

sheet1_name = "Sheet1"
sheet2_name = "2月运费"

key_field = "票据号"
compare_fields = ["运费业务承担"]
ignore_zero_blank_fields = ["地总计", "县总计"]

# 如果这些字段中有 VLOOKUP / 公式列，放在这里用于检测
formula_sensitive_fields = ["运费业务承担"]


# ====== 工具函数 ======
def get_headers(ws):
    headers = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(row=1, column=col).value
        if value is not None:
            headers[str(value).strip()] = col
    return headers


def normalize_value(value):
    """统一比较值，避免 1 和 1.0、空值等影响判断"""
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        if float(value).is_integer():
            return str(int(value))
        return str(float(value))
    return str(value).strip()


def build_data_map(ws, headers, key_col, fields):
    data_map = {}
    duplicate_keys = []

    for row in range(2, ws.max_row + 1):
        key_value = ws.cell(row=row, column=key_col).value
        key_value = normalize_value(key_value)

        if key_value == "":
            continue

        row_data = {
            "__row__": row
        }

        for field in fields:
            col = headers[field]
            row_data[field] = ws.cell(row=row, column=col).value

        if key_value in data_map:
            duplicate_keys.append(key_value)
        else:
            data_map[key_value] = row_data

    return data_map, duplicate_keys


def open_workbook_data_only(path):
    return load_workbook(path, data_only=True, keep_vba=True)


def open_workbook_formula(path):
    return load_workbook(path, data_only=False, keep_vba=True)


def count_formula_result_blanks(xlsx_path, sheet_name, fields, sample_rows=200):
    """
    检查：某些字段明明是公式，但 data_only 读取结果却为空
    如果这种情况较多，说明需要先让 Excel 重新计算保存
    """
    wb_formula = open_workbook_formula(xlsx_path)
    wb_value = open_workbook_data_only(xlsx_path)

    ws_formula = wb_formula[sheet_name]
    ws_value = wb_value[sheet_name]

    headers_formula = get_headers(ws_formula)
    headers_value = get_headers(ws_value)

    total_formula_cells = 0
    blank_result_cells = 0

    max_check_row = min(ws_formula.max_row, sample_rows)

    for field in fields:
        if field not in headers_formula or field not in headers_value:
            continue

        col_formula = headers_formula[field]
        col_value = headers_value[field]

        for row in range(2, max_check_row + 1):
            formula_cell = ws_formula.cell(row=row, column=col_formula).value
            value_cell = ws_value.cell(row=row, column=col_value).value

            if isinstance(formula_cell, str) and formula_cell.startswith("="):
                total_formula_cells += 1
                if value_cell is None or str(value_cell).strip() == "":
                    blank_result_cells += 1

    wb_formula.close()
    wb_value.close()

    return total_formula_cells, blank_result_cells


def recalculate_with_excel(file_path):
    """
    使用本机 Excel 重新计算并保存文件
    需要：
    1. Windows
    2. 已安装 Excel
    3. pip install pywin32
    """
    try:
        import win32com.client as win32
    except ImportError:
        raise Exception(
            "未安装 pywin32，无法自动调用 Excel 重算。\n"
            "请先执行：pip install pywin32"
        )

    abs_path = os.path.abspath(file_path)

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(abs_path)
        excel.Calculation = -4105   # xlCalculationAutomatic
        excel.CalculateFull()
        wb.RefreshAll()
        excel.CalculateUntilAsyncQueriesDone()
        wb.Save()
        wb.Close(SaveChanges=True)
    finally:
        excel.Quit()


def load_workbook_with_formula_support(file_path, sheet_names, sensitive_fields):
    """
    先直接读取缓存值；
    如果检测到公式结果为空，则自动调用 Excel 重算并再次读取。
    """
    print("第一步：尝试直接读取公式计算结果...")

    need_recalc = False

    for sname in sheet_names:
        total_formula_cells, blank_result_cells = count_formula_result_blanks(
            file_path, sname, sensitive_fields, sample_rows=300
        )
        print(f"页签【{sname}】检测到公式单元格 {total_formula_cells} 个，结果为空 {blank_result_cells} 个")

        # 只要有公式且空结果比例较高，就触发重算
        if total_formula_cells > 0 and blank_result_cells > 0:
            need_recalc = True

    if need_recalc:
        print("检测到公式结果可能未刷新，开始调用 Excel 重新计算并保存...")
        recalculate_with_excel(file_path)
        print("Excel 重算完成，重新读取文件。")
    else:
        print("未发现明显的公式缓存缺失，直接使用当前文件读取结果。")

    return open_workbook_data_only(file_path)


# ====== 读取工作簿 ======
wb = load_workbook_with_formula_support(
    input_file,
    [sheet1_name, sheet2_name],
    formula_sensitive_fields
)

if sheet1_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{sheet1_name}")

if sheet2_name not in wb.sheetnames:
    raise Exception(f"未找到页签：{sheet2_name}")

ws1 = wb[sheet1_name]
ws2 = wb[sheet2_name]

# ====== 获取表头 ======
headers1 = get_headers(ws1)
headers2 = get_headers(ws2)

required_fields = [key_field] + compare_fields

for field in required_fields:
    if field not in headers1:
        raise Exception(f"{sheet1_name} 页签中未找到列：{field}")
    if field not in headers2:
        raise Exception(f"{sheet2_name} 页签中未找到列：{field}")

key_col1 = headers1[key_field]
key_col2 = headers2[key_field]

# ====== 构建映射 ======
data1, dup1 = build_data_map(ws1, headers1, key_col1, compare_fields)
data2, dup2 = build_data_map(ws2, headers2, key_col2, compare_fields)

# ====== 对比数据 ======
all_keys = sorted(set(data1.keys()) | set(data2.keys()))

diff_rows = []
same_count = 0
missing_in_sheet1 = 0
missing_in_sheet2 = 0

for key in all_keys:
    row1 = data1.get(key)
    row2 = data2.get(key)

    if row1 is None:
        missing_in_sheet1 += 1
        diff_rows.append([
            key,
            "",
            "",
            "整行缺失",
            "",
            f"{sheet1_name}中不存在该票据号",
            f"{sheet2_name}第{row2['__row__']}行存在"
        ])
        continue

    if row2 is None:
        missing_in_sheet2 += 1
        diff_rows.append([
            key,
            "",
            "",
            "整行缺失",
            f"{sheet1_name}第{row1['__row__']}行存在",
            f"{sheet2_name}中不存在该票据号",
            ""
        ])
        continue

    has_diff = False
    for field in compare_fields:
        v1 = normalize_value(row1[field])
        v2 = normalize_value(row2[field])

        if field in ignore_zero_blank_fields:
            if (v1 == "0" and v2 == "") or (v1 == "" and v2 == "0"):
                continue

        if v1 != v2:
            has_diff = True
            diff_rows.append([
                key,
                row1["__row__"],
                row2["__row__"],
                field,
                v1,
                v2,
                "不一致"
            ])

    if not has_diff:
        same_count += 1

# ====== 生成结果工作簿 ======
result_wb = Workbook()

# 明细页
detail_ws = result_wb.active
detail_ws.title = "差异明细"
detail_ws.append([
    "票据号",
    "Sheet1行号",
    "2月运费行号",
    "检查字段",
    "Sheet1的值",
    "2月运费的值",
    "说明"
])

for row in diff_rows:
    detail_ws.append(row)

# 汇总页
summary_ws = result_wb.create_sheet("检查汇总")
summary_ws.append(["项目", "结果"])
summary_ws.append(["Sheet1页签", sheet1_name])
summary_ws.append(["2月运费页签", sheet2_name])
summary_ws.append(["检查主键", key_field])
summary_ws.append(["对比字段", "、".join(compare_fields)])
summary_ws.append(["Sheet1有效票据号数量", len(data1)])
summary_ws.append(["2月运费有效票据号数量", len(data2)])
summary_ws.append(["完全一致票据号数量", same_count])
summary_ws.append(["Sheet1缺失票据号数量", missing_in_sheet1])
summary_ws.append(["2月运费缺失票据号数量", missing_in_sheet2])
summary_ws.append(["差异明细条数", len(diff_rows)])
summary_ws.append(["Sheet1重复票据号数量", len(dup1)])
summary_ws.append(["2月运费重复票据号数量", len(dup2)])

# 重复票据号页
dup_ws = result_wb.create_sheet("重复票据号")
dup_ws.append(["页签", "重复票据号"])

for k in dup1:
    dup_ws.append([sheet1_name, k])

for k in dup2:
    dup_ws.append([sheet2_name, k])

if len(diff_rows) == 0:
    detail_ws.append(["", "", "", "", "", "", "未发现差异"])

# ====== 保存 ======
result_wb.save(output_file)

print(f"检查完成，结果已保存到：{output_file}")
print(f"完全一致票据号数量：{same_count}")
print(f"差异明细条数：{len(diff_rows)}")
print(f"{sheet1_name} 缺失票据号数量：{missing_in_sheet1}")
print(f"{sheet2_name} 缺失票据号数量：{missing_in_sheet2}")
print(f"{sheet1_name} 重复票据号数量：{len(dup1)}")
print(f"{sheet2_name} 重复票据号数量：{len(dup2)}")
