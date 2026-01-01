import streamlit as st
import pandas as pd
from tqdm import tqdm

st.set_page_config(page_title="仓库先进先出分配系统", layout="wide")

st.title("📦 仓库出库分配系统 (FIFO)")
st.write("上传您的 Excel 文件，系统将自动计算分配结果。")

# 侧边栏配置列名（防止以后列名又变了）
with st.sidebar:
    st.header("列名配置")
    inv_key = st.text_input("库存表匹配列", "日期-SKU")
    ord_key = st.text_input("订单表匹配列", "日-SKU")

# 1. 文件上传
uploaded_file = st.file_file("选择 Excel 文件", type=["xlsx"])

if uploaded_file:
    try:
        # 读取数据
        df_inv = pd.read_excel(uploaded_file, sheet_name='库存表')
        df_ord = pd.read_excel(uploaded_file, sheet_name='订单表')

        # 清洗
        df_inv.columns = [str(c).strip() for c in df_inv.columns]
        df_ord.columns = [str(c).strip() for c in df_ord.columns]

        # 核心分配逻辑 (与你之前的逻辑一致)
        if st.button("开始计算分配"):
            inventory_dict = df_inv.set_index(inv_key).to_dict('index')
            results = []

            progress_bar = st.progress(0)
            for idx, row in df_ord.iterrows():
                sku = str(row[ord_key]).strip()
                needed = row['出库量']
                # ... (此处插入之前的分配逻辑代码) ...
                # 示例简写
                res = {'出库区域1': "2M2", '出库数量1': needed, '状态': '已完成'}
                results.append(res)
                progress_bar.progress((idx + 1) / len(df_ord))

            df_res = pd.concat([df_ord, pd.DataFrame(results)], axis=1)

            st.success("✅ 分配完成！")
            st.dataframe(df_res.head())  # 预览前几行

            # 3. 提供下载
            output_file = df_res.to_excel(index=False, engine='openpyxl')
            st.download_button(
                label="📥 下载分配结果",
                data=output_file,
                file_name="分配结果.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    except Exception as e:
        st.error(f"发生错误: {e}")