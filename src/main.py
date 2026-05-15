import pandas as pd

# =========================
# 讀取 Excel
# =========================

purchase_df = pd.read_excel("data/進貨.xlsx")

sales_df = pd.read_excel("data/銷貨.xlsx")

opening_df = pd.read_excel("data/期初存貨.xlsx")

expense_df = pd.read_excel("data/費用分攤.xlsx")


# =========================
# 建立庫存結構
# =========================

inventory = {}


# =========================
# 載入期初存貨
# =========================

for index, row in opening_df.iterrows():

    product_code = row["貨品代號"]

    qty = row["數量"]

    unit_cost = row["單價"]

    if product_code not in inventory:
        inventory[product_code] = []

    inventory[product_code].append({
        "數量": qty,
        "單位成本": unit_cost
    })


# =========================
# 處理進貨資料
# =========================

# 依進貨單號分組
purchase_groups = purchase_df.groupby("單號")


for order_no, group in purchase_groups:

    # 找該進貨單的額外費用
    extra_expense = expense_df[
        expense_df["進貨單號"] == order_no
    ]["金額"].sum()

    # 該進貨單總商品金額
    total_amount = group["未稅本位幣"].sum()

    print(f"\n=== 處理進貨單：{order_no} ===")
    print(f"額外費用：{extra_expense}")

    # 一筆一筆商品處理
    for index, row in group.iterrows():

        product_code = row["品號"]

        qty = row["數量"]

        item_amount = row["未稅本位幣"]

        # 分攤比例
        ratio = item_amount / total_amount

        # 分攤費用
        allocated_expense = extra_expense * ratio

        # 總成本
        total_cost = item_amount + allocated_expense

        # 單位成本
        unit_cost = total_cost / qty

        print(f"\n品號：{product_code}")
        print(f"數量：{qty}")
        print(f"單位成本：{unit_cost}")

        # 如果品號不存在
        if product_code not in inventory:
            inventory[product_code] = []

        # 建立進貨批次
        inventory[product_code].append({
            "數量": qty,
            "單位成本": unit_cost
        })


# =========================
# FIFO 銷貨扣庫存
# =========================

sales_result = []

for index, row in sales_df.iterrows():

    sale_no = row["單號"]

    product_code = row["品號"]

    sale_qty = row["數量"]

    sales_amount = row["未稅本位幣"]

    print(f"\n\n=== 處理銷貨單：{sale_no} ===")

    # 沒庫存
    if product_code not in inventory:

        print("找不到庫存")

        continue

    remaining_qty = sale_qty

    total_cost = 0

    # FIFO
    while remaining_qty > 0:

        # 沒批次
        if len(inventory[product_code]) == 0:

            print("庫存不足")

            break

        # 第一批
        first_batch = inventory[product_code][0]

        batch_qty = first_batch["數量"]

        batch_cost = first_batch["單位成本"]

        # =========================
        # 整批扣完
        # =========================

        if batch_qty <= remaining_qty:

            used_qty = batch_qty

            cost = used_qty * batch_cost

            total_cost += cost

            remaining_qty -= used_qty

            # 移除批次
            inventory[product_code].pop(0)

            print(f"整批扣除：{used_qty}")

        # =========================
        # 部分扣除
        # =========================

        else:

            used_qty = remaining_qty

            cost = used_qty * batch_cost

            total_cost += cost

            # 更新剩餘數量
            first_batch["數量"] -= used_qty

            remaining_qty = 0

            print(f"部分扣除：{used_qty}")

    gross_profit = sales_amount - total_cost

    print(f"銷貨成本：{total_cost}")

    sales_result.append({

        "銷貨單號": sale_no,

        "品號": product_code,

        "銷貨數量": sale_qty,

        "銷貨收入": sales_amount,

        "銷貨成本": total_cost,

        "毛利": gross_profit
    })


# =========================
# 銷貨成本報表
# =========================

result_df = pd.DataFrame(sales_result)

print("\n\n=== 銷貨成本報表 ===")

print(result_df)


# =========================
# 顯示真正最後庫存
# =========================

print("\n\n=== 真正最後庫存 ===")

for product, batches in inventory.items():

    print(f"\n品號：{product}")

    for batch in batches:

        print(batch)

 # =========================
# 銷貨成本報表
# =========================

result_df = pd.DataFrame(sales_result)

print("\n\n=== 銷貨成本報表 ===")

print(result_df)


# =========================
# 匯出 Excel
# =========================

result_df.to_excel(

    "output/銷貨成本報表.xlsx",

    index=False

)

print("\nExcel 報表已匯出成功！")

# =========================
# 建立庫存結存報表
# =========================

inventory_summary = []

for product_code, batches in inventory.items():

    total_qty = 0

    total_amount = 0

    # 每個批次
    for batch in batches:

        qty = batch["數量"]

        unit_cost = batch["單位成本"]

        amount = qty * unit_cost

        total_qty += qty

        total_amount += amount

    # 平均成本
    if total_qty > 0:

        avg_cost = total_amount / total_qty

    else:

        avg_cost = 0

    inventory_summary.append({

        "品號": product_code,

        "剩餘數量": total_qty,

        "平均成本": round(avg_cost, 2),

        "庫存金額": round(total_amount, 2)
    })


# =========================
# 轉成 DataFrame
# =========================

inventory_summary_df = pd.DataFrame(inventory_summary)

print("\n\n=== 庫存結存報表 ===")

print(inventory_summary_df)

# =========================
# 匯出庫存結存報表
# =========================

inventory_summary_df.to_excel(

    "output/庫存結存報表.xlsx",

    index=False

)

print("\n庫存結存報表已匯出！")


