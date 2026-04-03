import math
import os
from collections import defaultdict

import pandas as pd


# =========================
# 可配置参数
# =========================
# 输入文件名，支持 xls/xlsx/xlsm
INPUT_FILE = "添加宏-3月31日提供2026年04月活动用宏说明.xlsm"
# 输出结果文件名
OUTPUT_FILE = "检查结果.xlsx"
# 读取的工作表索引或名称
SHEET_NAME = 0


# =========================
# 基础配置
# =========================
# 白名单赠品：无论触发什么活动都允许出现
FREE_GIFT_WHITELIST = {
    "公司资质",
    "小丁手提袋",
    "蛋白粉提袋",
    "新额木奇全产品手册",
}

# 主品活动的可计入购买量的产品
MAIN_BUY_PRODUCTS = {
    "槟榔十三味丸",
    "清肝二十七味丸",
    "那如三味丸",
    "玉簪清咽十五味丸",
    "利肝和胃丸",
    "阿拉坦五味丸",
    "暖宫七味丸",
    "二十五味珊瑚丸",
    "二十五味珍珠丸",
    "十五味龙胆花丸",
    "吉祥安坤丸",
    "红花清肝十三味丸",
    "八味獐牙菜胶囊",
    "宁心宝胶囊",
    "哈敦海鲁木勒十三味丸",
    "小儿清肺八味丸",
    "云香十五味丸",
    "胡日查六味丸",
    "益智温肾十味丸",
    "盐酸萘替芬溶液",
}

# 主品活动允许作为赠品的产品
MAIN_ALLOWED_GIFTS = {
    "益智温肾十味丸",
    "维生素AE胶丸",
    "胡日查六味丸",
    "二十五味珍珠丸",
    "阿拉坦五味丸",
    "玉簪清咽十五味丸",
    "小儿清肺八味丸",
    "哈敦海鲁木勒十三味丸",
    "云香十五味丸",
}

# 四品活动涉及的产品集合
FOUR_PRODUCTS = {
    "胡日查六味丸",
    "二十五味珍珠丸",
    "益智温肾十味丸",
    "维生素AE胶丸",
}

# 单品活动产品名称
DONKEY_BLOOD_PRODUCT = "二十五味驴血胶囊"
GUILING_PRODUCT = "桂灵丸"
AMINO_PRODUCT = "盐酸氨基葡萄糖颗粒"

# 辽宁专项允许的赠品范围
LIAONING_SPECIAL_ALLOWED = {
    "胡日查六味丸",
    "八味獐牙菜胶囊",
}

# 所有活动中涉及到的产品全集，用于识别“其他产品活动”
ALL_ACTIVITY_PRODUCTS = (
    set(MAIN_BUY_PRODUCTS)
    | FOUR_PRODUCTS
    | {DONKEY_BLOOD_PRODUCT, GUILING_PRODUCT, AMINO_PRODUCT}
)

# 输入表格必须包含的字段
REQUIRED_COLUMNS = [
    "日期",
    "购货单位编号",
    "购货单位",
    "通用名称",
    "数量",
    "付款方式",
    "所属省份",
    "底价金额",
]


# =========================
# 工具函数
# =========================
def normalize_text(v):
    # 统一空值与字符串的处理方式，避免空值导致判断异常
    if pd.isna(v):
        return ""
    return str(v).strip()


def normalize_product_name(name: str) -> str:
    """
    这里可按你的实际数据继续补充别名映射
    """
    # 先做基础清洗，再进行别名统一
    name = normalize_text(name)

    # 别名映射表：键为原始名称，值为标准名称
    alias_map = {
        "维生素AE胶丸": "维生素AE胶丸",
        "哈敦海鲁木勒十三味丸": "哈敦海鲁木勒十三味丸",
        "小儿清肺八味丸": "小儿清肺八味丸",
    }
    return alias_map.get(name, name)


def to_number(v, default=0):
    # 将字符串/数字安全转为 float，失败则回退默认值
    if pd.isna(v):
        return default
    try:
        s = str(v).replace(",", "").strip()
        if s == "":
            return default
        return float(s)
    except Exception:
        return default


def safe_int_qty(v):
    # 数量统一转为整数（四舍五入）
    return int(round(to_number(v, 0)))


def is_gift_payment(payment_text: str) -> bool:
    # 判断付款方式是否属于赠品（代销/公司）口径
    payment_text = normalize_text(payment_text)
    return ("代销" in payment_text) or ("公司" in payment_text)


def main_allowed_qty(buy_qty: int) -> int:
    # 主品活动：根据购买数量计算允许赠送量
    if buy_qty < 10:
        base = 0
    elif buy_qty < 20:
        base = 2
    elif buy_qty < 50:
        base = 8
    elif buy_qty < 100:
        base = 20
    else:
        base = 50

    # 叠加规则：20起每10送4、100起每2送1
    ratio_10_4 = (buy_qty // 10) * 4 if buy_qty >= 20 else 0
    ratio_2_1 = (buy_qty // 2) if buy_qty >= 100 else 0
    return max(base, ratio_10_4, ratio_2_1)


def donkey_allowed_qty(buy_qty: int, province: str) -> int:
    # 驴血活动：安徽采用专属比例
    if province == "安徽":
        return (buy_qty // 20) * 4

    # 其他省份采用阶梯档位
    if buy_qty < 15:
        return 0
    elif buy_qty < 30:
        return 3
    elif buy_qty < 60:
        return 6
    elif buy_qty < 162:
        return 15
    else:
        return 54


def guiling_allowed_qty(buy_qty: int) -> int:
    # 桂灵丸活动：每10送2
    return (buy_qty // 10) * 2


def amino_allowed_qty(buy_qty: int) -> int:
    # 氨基活动：按50/20/10档位循环取最大组合
    q50 = buy_qty // 50
    r1 = buy_qty % 50
    q20 = r1 // 20
    r2 = r1 % 20
    q10 = r2 // 10
    return q50 * 8 + q20 * 3 + q10 * 1


def four_allowed_qty(buy_qty: int, province: str) -> int:
    # 四品活动：黑龙江、辽宁与其他省份比例不同
    if province in {"黑龙江", "辽宁"}:
        return (buy_qty // 10) * 5
    return (buy_qty // 20) * 10


def liaoning_binglang_allowed_qty(buy_qty: int, province: str) -> int:
    # 辽宁槟榔专项：仅辽宁生效
    if province != "辽宁":
        return 0
    return (buy_qty // 10) * 4


def liaoning_bawei_allowed_qty(buy_qty: int, province: str) -> int:
    # 辽宁八味专项：仅辽宁生效
    if province != "辽宁":
        return 0
    return (buy_qty // 10) * 2


def result_by_compare(actual: int, allowed: int, trigger_buy: int | float | bool):
    # 未触发活动时不做判定，否则按实际与允许量比较
    if not trigger_buy:
        return "未触发"
    if actual > allowed:
        return "不合格（多赠）"
    elif actual < allowed:
        return "少赠提醒"
    else:
        return "合格"


def append_issue(issue_list, date_, customer_code, customer_name, province, issue_type, product, qty, detail):
    # 统一的问题明细记录结构
    issue_list.append({
        "日期": date_,
        "购货单位编号": customer_code,
        "购货单位": customer_name,
        "所属省份": province,
        "问题类型": issue_type,
        "通用名称": product,
        "数量": qty,
        "问题说明": detail,
    })


# =========================
# 读取并预处理
# =========================
# 根据扩展名选择读取引擎
def read_excel_file(path, sheet_name=0):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        return pd.read_excel(path, sheet_name=sheet_name, engine="xlrd")
    return pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl")


def validate_columns(df: pd.DataFrame):
    # 校验必要列是否缺失
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"缺少必要列：{missing}")


def preprocess(df: pd.DataFrame) -> pd.DataFrame:
    # 预处理：字段清洗、数量转整、标记是否赠品
    df = df.copy()

    for col in ["日期", "购货单位编号", "购货单位", "通用名称", "付款方式", "所属省份"]:
        df[col] = df[col].apply(normalize_text)

    df["通用名称"] = df["通用名称"].apply(normalize_product_name)
    df["数量"] = df["数量"].apply(safe_int_qty)
    df["底价金额"] = df["底价金额"].apply(lambda x: to_number(x, 0))
    df["is_gift"] = df["付款方式"].apply(is_gift_payment)

    return df


# =========================
# 核心检查逻辑
# =========================
# 按“日期+购货单位编号”分组进行活动校验
def audit_group(group_df: pd.DataFrame):
    issues = []

    # 组内基础信息统一取首行
    first_row = group_df.iloc[0]
    date_ = first_row["日期"]
    customer_code = first_row["购货单位编号"]
    customer_name = first_row["购货单位"]
    province = first_row["所属省份"]

    # 区分购买行与赠品行
    buy_df = group_df[group_df["is_gift"] == False].copy()
    gift_df = group_df[group_df["is_gift"] == True].copy()

    # 汇总购买数量（按通用名称）
    buy_qty_by_product = defaultdict(int)
    for _, row in buy_df.iterrows():
        buy_qty_by_product[row["通用名称"]] += int(row["数量"])

    # 汇总赠品数量（按通用名称）
    gift_qty_by_product = defaultdict(int)
    for _, row in gift_df.iterrows():
        gift_qty_by_product[row["通用名称"]] += int(row["数量"])

    # 组内底价金额取首个非零值
    group_floor_price = 0
    floor_candidates = [to_number(v, 0) for v in group_df["底价金额"].tolist() if to_number(v, 0) != 0]
    if floor_candidates:
        group_floor_price = floor_candidates[0]

    # 计算各活动的购买量
    main_buy_qty = sum(qty for p, qty in buy_qty_by_product.items() if p in MAIN_BUY_PRODUCTS)
    donkey_buy_qty = buy_qty_by_product[DONKEY_BLOOD_PRODUCT]
    guiling_buy_qty = buy_qty_by_product[GUILING_PRODUCT]
    amino_buy_qty = buy_qty_by_product[AMINO_PRODUCT]
    four_buy_qty = sum(qty for p, qty in buy_qty_by_product.items() if p in FOUR_PRODUCTS)

    liaoning_binglang_buy_qty = buy_qty_by_product["槟榔十三味丸"]
    liaoning_bawei_buy_qty = buy_qty_by_product["八味獐牙菜胶囊"]

    # 其他产品活动：非活动产品且底价金额>800才触发
    other_buy_qty = sum(qty for p, qty in buy_qty_by_product.items() if p not in ALL_ACTIVITY_PRODUCTS)
    other_triggered = other_buy_qty > 0 and group_floor_price > 800

    # 计算各活动允许赠送量
    main_allowed = main_allowed_qty(main_buy_qty)
    donkey_allowed = donkey_allowed_qty(donkey_buy_qty, province)
    guiling_allowed = guiling_allowed_qty(guiling_buy_qty)
    amino_allowed = amino_allowed_qty(amino_buy_qty)
    four_allowed = four_allowed_qty(four_buy_qty, province)
    other_allowed = 10 if other_triggered else 0

    liaoning_binglang_allowed = liaoning_binglang_allowed_qty(liaoning_binglang_buy_qty, province)
    liaoning_bawei_allowed = liaoning_bawei_allowed_qty(liaoning_bawei_buy_qty, province)

    # 汇总本组触发的活动及对应允许赠品集合
    triggered_activities = []

    if main_buy_qty > 0:
        triggered_activities.append(("主品活动", set(MAIN_ALLOWED_GIFTS)))
    if donkey_buy_qty > 0:
        triggered_activities.append(("驴血活动", {DONKEY_BLOOD_PRODUCT}))
    if guiling_buy_qty > 0:
        triggered_activities.append(("桂灵丸活动", {GUILING_PRODUCT}))
    if amino_buy_qty > 0:
        triggered_activities.append(("氨基葡萄糖活动", {AMINO_PRODUCT}))
    if other_triggered:
        triggered_activities.append(("其他产品活动", {"维生素AE胶丸"}))
    if province == "辽宁" and liaoning_binglang_buy_qty > 0:
        triggered_activities.append(("辽宁专项-槟榔十三味丸", {"胡日查六味丸"}))
    if province == "辽宁" and liaoning_bawei_buy_qty > 0:
        triggered_activities.append(("辽宁专项-八味獐牙菜胶囊", {"八味獐牙菜胶囊"}))
    if four_buy_qty > 0:
        triggered_activities.append(("四品活动", set(FOUR_PRODUCTS)))

    # 合并所有活动允许赠品的并集，用于违规赠品检测
    union_allowed_products = set()
    for _, allowed_set in triggered_activities:
        union_allowed_products |= allowed_set

    # 标记组内违规赠品
    invalid_gift_count = 0
    invalid_gift_products = []

    for _, row in gift_df.iterrows():
        product = row["通用名称"]
        qty = int(row["数量"])

        # 白名单赠品直接放行
        if product in FREE_GIFT_WHITELIST:
            continue

        # 未在允许范围内视为违规赠品
        if product not in union_allowed_products:
            invalid_gift_count += qty
            invalid_gift_products.append(product)
            append_issue(
                issues,
                date_, customer_code, customer_name, province,
                "不合格（违规赠品）",
                product,
                qty,
                f"该组未触发可赠送【{product}】的活动，或该赠品不属于当前触发活动允许赠品范围。"
            )

    # 计算各活动实际赠送量
    main_actual = sum(qty for p, qty in gift_qty_by_product.items() if p in MAIN_ALLOWED_GIFTS)
    donkey_actual = gift_qty_by_product[DONKEY_BLOOD_PRODUCT]
    guiling_actual = gift_qty_by_product[GUILING_PRODUCT]
    amino_actual = gift_qty_by_product[AMINO_PRODUCT]
    four_actual = sum(qty for p, qty in gift_qty_by_product.items() if p in FOUR_PRODUCTS)
    other_actual = gift_qty_by_product["维生素AE胶丸"] if other_triggered else 0

    liaoning_binglang_actual = gift_qty_by_product["胡日查六味丸"] if province == "辽宁" else 0
    liaoning_bawei_actual = gift_qty_by_product["八味獐牙菜胶囊"] if province == "辽宁" else 0

    # 得出各活动合格/多赠/少赠结果
    main_result = result_by_compare(main_actual, main_allowed, main_buy_qty > 0)
    donkey_result = result_by_compare(donkey_actual, donkey_allowed, donkey_buy_qty > 0)
    guiling_result = result_by_compare(guiling_actual, guiling_allowed, guiling_buy_qty > 0)
    amino_result = result_by_compare(amino_actual, amino_allowed, amino_buy_qty > 0)
    four_result = result_by_compare(four_actual, four_allowed, four_buy_qty > 0)
    other_result = result_by_compare(other_actual, other_allowed, other_triggered)

    ln_binglang_result = result_by_compare(
        liaoning_binglang_actual,
        liaoning_binglang_allowed,
        province == "辽宁" and liaoning_binglang_buy_qty > 0
    )
    ln_bawei_result = result_by_compare(
        liaoning_bawei_actual,
        liaoning_bawei_allowed,
        province == "辽宁" and liaoning_bawei_buy_qty > 0
    )

    # 将多赠/少赠写入问题明细
    def check_and_append(activity_name, buy_qty, allowed, actual, result_text):
        if result_text == "不合格（多赠）":
            append_issue(
                issues,
                date_, customer_code, customer_name, province,
                "不合格（多赠）",
                "",
                actual,
                f"{activity_name}：购买量={buy_qty}，允许赠送={allowed}，实际赠送={actual}"
            )
        elif result_text == "少赠提醒":
            append_issue(
                issues,
                date_, customer_code, customer_name, province,
                "少赠提醒",
                "",
                actual,
                f"{activity_name}：购买量={buy_qty}，允许赠送={allowed}，实际赠送={actual}"
            )

    check_and_append("主品活动", main_buy_qty, main_allowed, main_actual, main_result)
    check_and_append("驴血活动", donkey_buy_qty, donkey_allowed, donkey_actual, donkey_result)
    check_and_append("桂灵丸活动", guiling_buy_qty, guiling_allowed, guiling_actual, guiling_result)
    check_and_append("氨基葡萄糖活动", amino_buy_qty, amino_allowed, amino_actual, amino_result)
    check_and_append("四品活动", four_buy_qty, four_allowed, four_actual, four_result)

    if other_triggered:
        check_and_append("其他产品活动", other_buy_qty, other_allowed, other_actual, other_result)

    if province == "辽宁" and liaoning_binglang_buy_qty > 0:
        check_and_append("辽宁专项-槟榔十三味丸", liaoning_binglang_buy_qty, liaoning_binglang_allowed, liaoning_binglang_actual, ln_binglang_result)

    if province == "辽宁" and liaoning_bawei_buy_qty > 0:
        check_and_append("辽宁专项-八味獐牙菜胶囊", liaoning_bawei_buy_qty, liaoning_bawei_allowed, liaoning_bawei_actual, ln_bawei_result)

    # 综合结果取各活动结果优先级
    all_results = [
        main_result,
        donkey_result,
        guiling_result,
        amino_result,
        four_result,
        other_result,
        ln_binglang_result,
        ln_bawei_result,
    ]

    has_invalid = invalid_gift_count > 0
    has_over = any(r == "不合格（多赠）" for r in all_results)
    has_less = any(r == "少赠提醒" for r in all_results)

    # 违规赠品优先级最高，其次多赠，再是少赠
    if has_invalid:
        overall_result = "不合格（违规赠品）"
    elif has_over:
        overall_result = "不合格（多赠）"
    elif has_less:
        overall_result = "少赠提醒"
    else:
        overall_result = "合格"

    # 问题说明汇总去重
    issue_summary = "；".join(sorted(set([i["问题类型"] + ":" + i["问题说明"] for i in issues])))

    # 分组结果明细
    group_result = {
        "日期": date_,
        "购货单位编号": customer_code,
        "购货单位": customer_name,
        "所属省份": province,

        "主品购买量": main_buy_qty,
        "主品允许赠送量": main_allowed,
        "主品实际赠送量": main_actual,
        "主品结果": main_result,

        "驴血购买量": donkey_buy_qty,
        "驴血允许赠送量": donkey_allowed,
        "驴血实际赠送量": donkey_actual,
        "驴血结果": donkey_result,

        "桂灵丸购买量": guiling_buy_qty,
        "桂灵丸允许赠送量": guiling_allowed,
        "桂灵丸实际赠送量": guiling_actual,
        "桂灵丸结果": guiling_result,

        "氨基葡萄糖购买量": amino_buy_qty,
        "氨基葡萄糖允许赠送量": amino_allowed,
        "氨基葡萄糖实际赠送量": amino_actual,
        "氨基葡萄糖结果": amino_result,

        "四品购买量": four_buy_qty,
        "四品允许赠送量": four_allowed,
        "四品实际赠送量": four_actual,
        "四品结果": four_result,

        "其他产品购买量": other_buy_qty,
        "底价金额(取组内一个)": group_floor_price,
        "其他产品活动允许赠送量": other_allowed,
        "其他产品活动实际赠送量": other_actual,
        "其他产品活动结果": other_result,

        "辽宁专项-槟榔购买量": liaoning_binglang_buy_qty if province == "辽宁" else 0,
        "辽宁专项-槟榔允许赠送量": liaoning_binglang_allowed if province == "辽宁" else 0,
        "辽宁专项-槟榔实际赠送量": liaoning_binglang_actual if province == "辽宁" else 0,
        "辽宁专项-槟榔结果": ln_binglang_result if province == "辽宁" else "未触发",

        "辽宁专项-八味购买量": liaoning_bawei_buy_qty if province == "辽宁" else 0,
        "辽宁专项-八味允许赠送量": liaoning_bawei_allowed if province == "辽宁" else 0,
        "辽宁专项-八味实际赠送量": liaoning_bawei_actual if province == "辽宁" else 0,
        "辽宁专项-八味结果": ln_bawei_result if province == "辽宁" else "未触发",

        "是否存在违规赠品": "是" if has_invalid else "否",
        "综合结果": overall_result,
        "问题说明": issue_summary,
    }

    return group_result, issues


# =========================
# 主流程
# =========================
# 读取、校验、分组、审计并输出结果
def main():
    print(f"正在读取文件：{INPUT_FILE}")
    df = read_excel_file(INPUT_FILE, SHEET_NAME)
    validate_columns(df)
    df = preprocess(df)

    group_results = []
    issue_details = []

    # 以日期+购货单位编号为一组
    grouped = df.groupby(["日期", "购货单位编号"], dropna=False, sort=False)

    for _, group_df in grouped:
        group_result, issues = audit_group(group_df)
        group_results.append(group_result)
        issue_details.extend(issues)

    group_result_df = pd.DataFrame(group_results)
    issue_detail_df = pd.DataFrame(issue_details)

    # 没有问题明细时仍输出表头
    if issue_detail_df.empty:
        issue_detail_df = pd.DataFrame(columns=[
            "日期", "购货单位编号", "购货单位", "所属省份", "问题类型", "通用名称", "数量", "问题说明"
        ])

    # 输出结果文件：分组结果、问题明细、原始数据
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        group_result_df.to_excel(writer, index=False, sheet_name="分组结果")
        issue_detail_df.to_excel(writer, index=False, sheet_name="问题明细")
        df.to_excel(writer, index=False, sheet_name="原始数据_含标记")

    print(f"检查完成，结果已输出：{OUTPUT_FILE}")


if __name__ == "__main__":
    main()
