import streamlit as st
import pandas as pd

# =========================
# 網頁標題
# =========================

st.title("進銷存 FIFO 成本系統")

st.write("歡迎使用 ERP 成本系統")


# =========================
# 上傳 Excel
# =========================

purchase_file = st.file_uploader(

    "上傳進貨資料",

    type=["xlsx"]
)

sales_file = st.file_uploader(

    "上傳銷貨資料",

    type=["xlsx"]
)

opening_file = st.file_uploader(

    "上傳期初存貨",

    type=["xlsx"]
)

expense_file = st.file_uploader(

    "上傳費用分攤",

    type=["xlsx"]
)


# =========================
# 開始計算
# =========================

if st.button("開始計算 FIFO 成本"):

    # 確認檔案都有上傳
    if purchase_file and sales_file and opening_file and expense_file:

        # 讀取 Excel
        purchase_df = pd.read_excel(purchase_file)

        sales_df = pd.read_excel(sales_file)

        opening_df = pd.read_excel(opening_file)

        expense_df = pd.read_excel(expense_file)

        st.success("Excel 讀取成功！")

        # 顯示資料
        st.subheader("進貨資料")

        st.dataframe(purchase_df)

        st.subheader("銷貨資料")

        st.dataframe(sales_df)

    else:

        st.error("請上傳所有 Excel 檔案")