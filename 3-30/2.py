from collections import defaultdict
from datetime import datetime
from openpyxl import load_workbook


def normalize_text(value):
    # 统一处理空值与去空格
    if value is None:
        return ""
    return str(value).strip()


def normalize_header(value):
    # 统一表头，便于匹配列名
    text = normalize_text(value)
    for ch in [" ", "/", "\\", "_", "-", "（", "）", "(", ")", ":", "："]:
        text = text.replace(ch, "")
    return text


def normalize_date(value):
    # 统一日期作为分组键
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    return normalize_text(value)


def find_column(headers, keywords):
    # 从表头中按关键字模糊匹配列
    for idx, header in enumerate(headers, start=1):
        text = normalize_header(header)
        for key in keywords:
            if normalize_header(key) in text:
                return idx
    return None


def to_number(value):
    # 安全转换数值
    if value is None or value == "":
        return 0.0
    try:
        return float(value)
    except Exception:
        text = normalize_text(value).replace(",", "")
        try:
            return float(text)
        except Exception:
            return 0.0


def main():
    file_path = r"添加宏-3月31日提供2026年04月活动用宏说明.xlsm"
    print("开始处理文件：", file_path)
    workbook = load_workbook(file_path, keep_vba=True, data_only=True)
    if "原表" not in workbook.sheetnames or "员工" not in workbook.sheetnames:
        raise ValueError("需要包含“原表”和“员工”页签")

    sheet_main = workbook["原表"]
    sheet_staff = workbook["员工"]

    main_headers = [cell.value for cell in sheet_main[1]]
    staff_headers = [cell.value for cell in sheet_staff[1]]

    col_sales = find_column(main_headers, ["业务/营业员"])
    col_customer = find_column(main_headers, ["购货单位编号"])
    col_date = find_column(main_headers, ["日期"])
    col_pay = find_column(main_headers, ["付款方式"])
    col_amount_a = find_column(
        main_headers,
        ["价格一"],
    )
    col_amount_b = find_column(
        main_headers,
        ["价格四"],
    )

    col_staff_name = find_column(staff_headers, ["业务员"])
    col_staff_flag = find_column(staff_headers, ["标记"])

    required_cols = [col_sales, col_customer, col_date, col_pay, col_amount_a, col_amount_b, col_staff_name, col_staff_flag]
    if any(col is None for col in required_cols):
        main_headers_text = " | ".join([normalize_text(h) for h in main_headers if normalize_text(h)])
        staff_headers_text = " | ".join([normalize_text(h) for h in staff_headers if normalize_text(h)])
        raise ValueError(
            "请检查列名是否正确。原表列名：" + main_headers_text + "。员工列名：" + staff_headers_text
        )
    print("列匹配完成：开始汇总并写入底价金额")

    staff_flag_map = {}
    for row in sheet_staff.iter_rows(min_row=2, values_only=True):
        name = normalize_text(row[col_staff_name - 1])
        flag = normalize_text(row[col_staff_flag - 1]).upper()
        if name:
            staff_flag_map[name] = flag

    group_sum = defaultdict(float)
    for row in sheet_main.iter_rows(min_row=2, values_only=True):
        name = normalize_text(row[col_sales - 1])
        flag = staff_flag_map.get(name, "A")
        customer = normalize_text(row[col_customer - 1])
        date_key = normalize_date(row[col_date - 1])
        pay = normalize_text(row[col_pay - 1])
        if "代销" in pay or "公司" in pay:
            continue
        amount = row[col_amount_a - 1] if flag == "A" else row[col_amount_b - 1]
        key = (customer, date_key)
        group_sum[key] += to_number(amount)

    col_bottom = find_column(main_headers, ["底价金额"])
    if col_bottom is None:
        col_bottom = sheet_main.max_column + 1
        sheet_main.cell(row=1, column=col_bottom, value="底价金额")
        print("已新增底价金额列")

    for row_idx in range(2, sheet_main.max_row + 1):
        customer = normalize_text(sheet_main.cell(row=row_idx, column=col_customer).value)
        date_key = normalize_date(sheet_main.cell(row=row_idx, column=col_date).value)
        key = (customer, date_key)
        sheet_main.cell(row=row_idx, column=col_bottom, value=group_sum.get(key, 0.0))

    workbook.save(file_path)
    print("处理完成，已写回原文件")


if __name__ == "__main__":
    main()
