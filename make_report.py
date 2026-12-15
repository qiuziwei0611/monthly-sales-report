# 第 17 课 · 月度销售报表工具（2026-12-15 起）
#
# 数据：销售明细_12月.xlsx（9 行）
#   ⚠ 这张表我故意弄脏了。有 6 处问题，你自己找，我不告诉你在哪。
#
# 最终交付：报表生成器.py
#   双击能跑 → 输出 月度报表.xlsx（带格式）→ 附带 README
#   这就是里程碑 A：拿一张没见过的脏表，2 小时内变成能交出去的报表

import pandas as pd
def main():#全部放进一个函数里,如果正常直接跳过except执行后面的，不正常直接return
    try:
        df = pd.read_excel("销售明细_12月.xlsx")
    except FileNotFoundError:
        print("没找到明细表，请把 销售明细_12月.xlsx 放到同一个文件夹里")
        return 

# ══ 第 0 步 · 先探查，别急着算 ═════════════════════════════
# 别人给的每一张表，第一件事都是摸清它长什么样。
# 这 7 行原样跑，把输出看清楚：
    print("=== 形状 ===", df.shape)
    print("=== 类型 ===")
    print(df.dtypes)
    print("=== 全表 ===")
    print(df.to_string())
    print("=== 空值 ===")
    print(df.isna().sum())
    print("=== 城市有几种写法 ===")
    print(df["城市"].unique())
    print("=== 单价有几种样子 ===")
    print(df["单价"].unique())
    print("=== 完全重复的行有几条 ===", df.duplicated().sum())

    # 跑完回我一句：你发现了几处问题？分别是什么？
    # （别说"大概"这种，要指到行号和值）


    # ══ 第 1 步 · 洗「城市」这一列 ════════════════════════════
    # 目标：让城市只剩 杭州 / 上海 / 北京 三种写法。
    #
    # 提示（三行就能搞定）：
    #   s = df["城市"]                      先拿这一列
    #   s.str.strip()                       去掉每个值的两头空格（.str 表示"对整列的每个值做"）
    #   .str.replace("杭州市", "杭州")       别名合并
    #   df["城市"] = ...                    洗好的写回原表
    #
    # 写完用这个检查：应该看到 杭州 4 / 上海 3 / 北京 2
    #   print(df["城市"].value_counts())

    # 你的代码写这里：
    df["城市"] = df["城市"].str.strip().str.replace("杭州市","杭州")
    print(df["城市"].value_counts())

    # 检查：


    # ══ 后面几步先别动，第 1 步过了再给 ══════════════════════
    # 第 2 步 洗单价（有一个带 ¥ 的，有一个空的）
    # 第 3 步 去掉完全重复的行
    # 第 4 步 算总价、按城市汇总（杭州 307.70 / 上海 186.00 / 北京 416.00，总计 909.70）
    # 第 5 步 排序，写成带格式的 Excel
    # 第 6 步 包成函数 + 错误提示 + README

    #洗单价：变文本 → 删符号 → 变数字，最后接住
    df["单价"] = pd.to_numeric(df["单价"].astype(str).str.replace("¥", "", regex=False), errors="coerce")
    print(df["单价"])

    df = df.dropna(subset = ["单价"])#删空格
    df = df.drop_duplicates()
    #print(df["单价"])

    df["总价"] = df["单价"]*df["数量"]
    df_citysum = df.groupby("城市")["总价"].sum()
    print(df_citysum)
    print(f"总计  {df_citysum.sum():.2f}")

    city_sum = df_citysum.sort_values(ascending = False).round(2)

    import openpyxl 
    from openpyxl.styles import Font, PatternFill, Alignment

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "城市汇总"# 不写文件名

    ws["A1"] = "2026 年 12 月 · 城市销售汇总"
    ws["A1"].font = Font(size=14, bold=True)
    ws.merge_cells("A1:B1")
    ws["A1"].alignment = Alignment(horizontal="center")

    for i, h in enumerate(["城市", "销售额（元）"], start=1):
        c = ws.cell(row=3, column=i, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
        c.alignment = Alignment(horizontal="center")

    row = 4
    for city, money in city_sum.items():
        ws.cell(row=row, column=1, value=city)
        c = ws.cell(row=row, column=2, value=float(money))
        c.number_format = "#,##0.00"
        row += 1

    ws.cell(row=row, column=1, value="合计").font = Font(bold=True)
    c = ws.cell(row=row, column=2, value=float(city_sum.sum()))
    c.number_format = "#,##0.00"
    c.font = Font(bold=True)

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 20



    try:
        wb.save("月度报表.xlsx")
        print("已生成 月度报表.xlsx")
    except PermissionError:
        print("请关闭正在打开的月度报表.xlsx")
main()

