import streamlit as st
import pandas as pd
import io

# 设置网页标题
st.set_page_config(page_title="FIFO库存分配工具", layout="wide")

st.title("📦 仓库先进先出 (FIFO) 自动分配系统")

# --- 侧边栏配置 ---
with st.sidebar:
    st.header("⚙️ 列名配置")
    inv_key = st.text_input("库存表SKU列名", "日期-SKU")
    ord_key = st.text_input("订单表SKU列名", "日-SKU")
    order_qty_col = st.text_input("需求量列名", "出库量")

uploaded_file = st.file_uploader("请上传 Excel 文件", type=["xlsx"])

if uploaded_file:
    try:
        # 读取数据
        df_inv = pd.read_excel(uploaded_file, sheet_name='库存表')
        df_ord = pd.read_excel(uploaded_file, sheet_name='订单表')

        # 清洗列名空格
        df_inv.columns = [str(c).strip() for c in df_inv.columns]
        df_ord.columns = [str(c).strip() for c in df_ord.columns]

        if st.button("🚀 开始执行分配"):
            # 定义库存相关列
            inv_qty_1, inv_area_1 = '拣选面库存数量-个', '拣选面库存区域'
            inv_qty_2, inv_area_2 = '当日拣选面补入数量-个', '最终出库区域2'

            # 构建库存字典
            df_inv[inv_key] = df_inv[inv_key].astype(str).str.strip()
            inventory_dict = df_inv.set_index(inv_key).to_dict('index')

            results = []
            # 使用 Streamlit 自带进度条替代 tqdm
            progress_bar = st.progress(0)
            total_rows = len(df_ord)

            for idx, row in df_ord.iterrows():
                sku = str(row[ord_key]).strip()
                needed = row[order_qty_col]
                res = {'出库区域1': "", '出库数量1': 0, '出库区域2': "", '出库数量2': 0, '状态': '已完成'}

                if sku in inventory_dict:
                    inv = inventory_dict[sku]
                    # 区域1分配
                    if inv[inv_qty_1] > 0 and needed > 0:
                        take = min(inv[inv_qty_1], needed)
                        res['出库区域1'], res['出库数量1'] = inv[inv_area_1], take
                        inv[inv_qty_1] -= take
                        needed -= take
                    # 区域2分配
                    if inv[inv_qty_2] > 0 and needed > 0:
                        take = min(inv[inv_qty_2], needed)
                        res['出库区域2'], res['出库数量2'] = inv[inv_area_2], take
                        inv[inv_qty_2] -= take
                        needed -= take
                    if needed > 0: res['状态'] = f"库存不足(缺{needed})"
                else:
                    res['状态'] = "SKU未找到"
                
                results.append(res)
                # 更新进度条
                progress_bar.progress((idx + 1) / total_rows)

            # 合并并展示结果
            df_final = pd.concat([df_ord, pd.DataFrame(results)], axis=1)
            st.success("✅ 分配完毕！")
            st.dataframe(df_final.head(50)) 

            # 生成下载文件
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df_final.to_excel(writer, index=False)
            
            st.download_button(
                label="📥 点击下载分配结果表格",
                data=output.getvalue(),
                file_name="FIFO分配结果.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    except Exception as e:
        st.error(f"❌ 运行失败: {e}")
