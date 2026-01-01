import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="通用FIFO分配工具", layout="wide")
st.title("🔄 通用库存先进先出 (FIFO) 分配系统")

uploaded_file = st.file_uploader("第一步：上传 Excel 文件", type=["xlsx"])

if uploaded_file:
    # 获取所有工作表名称
    all_sheets = pd.ExcelFile(uploaded_file).sheet_names
    
    col1, col2 = st.columns(2)
    with col1:
        inv_sheet = st.selectbox("选择【库存表】所在工作表", all_sheets)
    with col2:
        ord_sheet = st.selectbox("选择【订单表】所在工作表", all_sheets)

    # 读取选中的数据
    df_inv = pd.read_excel(uploaded_file, sheet_name=inv_sheet)
    df_ord = pd.read_excel(uploaded_file, sheet_name=ord_sheet)
    
    st.divider()
    st.subheader("第二步：配置列映射（告诉系统哪一列代表什么）")
    
    m1, m2, m3 = st.columns(3)
    with m1:
        st.info("核心匹配列")
        inv_key = st.selectbox("库存表：SKU/唯一标识列", df_inv.columns)
        ord_key = st.selectbox("订单表：SKU/唯一标识列", df_ord.columns)
    with m2:
        st.info("需求量列")
        ord_qty_col = st.selectbox("订单表：需要出库的数量列", df_ord.columns)
    with m3:
        st.info("库存货源列 (按顺序扣减)")
        # 允许多选，实现从库位A扣完扣库位B，以此类推
        inv_qty_cols = st.multiselect("库存表：库存数量列 (可多选，按选择顺序先进先出)", df_inv.columns)
        # 获取对应的库位名称列（可选）
        inv_area_cols = st.multiselect("库存表：库位名称列 (顺序须与上方数量列一致)", df_inv.columns)

    if st.button("🚀 开始计算通用分配"):
        if not inv_qty_cols:
            st.error("请至少选择一个库存数量列！")
        else:
            # 逻辑处理
            inventory_dict = df_inv.set_index(inv_key).to_dict('index')
            results = []
            progress_bar = st.progress(0)
            
            for idx, row in df_ord.iterrows():
                sku = str(row[ord_key]).strip()
                needed = row[ord_qty_col]
                
                # 初始化分配详情
                alloc_detail = {"分配状态": "已完成"}
                
                if sku in inventory_dict:
                    inv_row = inventory_dict[sku]
                    # 循环用户选择的多个库存列
                    for i, q_col in enumerate(inv_qty_cols):
                        if needed <= 0: break
                        
                        current_stock = inv_row.get(q_col, 0)
                        if current_stock > 0:
                            take = min(current_stock, needed)
                            # 记录分配数量
                            alloc_detail[f"从[{q_col}]出库数量"] = take
                            # 如果有对应的库位名，也记录下来
                            if i < len(inv_area_cols):
                                alloc_detail[f"出库位置{i+1}"] = inv_row.get(inv_area_cols[i], "")
                            
                            inv_row[q_col] -= take
                            needed -= take
                    
                    if needed > 0:
                        alloc_detail["分配状态"] = f"库存不足(缺{needed})"
                else:
                    alloc_detail["分配状态"] = "SKU不存在"
                
                results.append(alloc_detail)
                progress_bar.progress((idx + 1) / len(df_ord))

            # 导出结果
            df_res = pd.DataFrame(results)
            df_final = pd.concat([df_ord, df_res], axis=1)
            st.success("处理成功！")
            st.dataframe(df_final.head(100))

            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df_final.to_excel(writer, index=False)
            
            st.download_button("📥 下载通用分配结果", output.getvalue(), "Universal_FIFO_Result.xlsx")
