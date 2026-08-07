import streamlit as st
import pandas as pd
import re
import io

# 設定網頁基本資訊
st.set_page_config(page_title="自動化訂單處理系統", layout="centered")

st.title("📦 每日訂單轉化系統")
st.write("請在下方貼上來自 WhatsApp 或 IG 的訂單文字，系統會自動計算總數並生成確認清單。")

# 文字輸入區
raw_text = st.text_area("📋 貼上訂單文字：", height=300)

# 觸發轉化的按鈕
if st.button("✨ 轉化為總結清單"):
    if raw_text.strip() == "":
        st.warning("⚠️ 請先貼上訂單內容！")
    else:
        summary = {}
        # 正則表達式捕捉產品名稱、價格、數量
        pattern = re.compile(r'(?:➥\s*)?(.*?)\s*(?:\$(\d+))?\s*[xX]\s*(\d+)\s*件')
        
        for match in pattern.finditer(raw_text):
            name = match.group(1).strip()
            price = f"${match.group(2)}" if match.group(2) else "未標明"
            qty = int(match.group(3))
            key = (name, price)
            summary[key] = summary.get(key, 0) + qty
            
        results = [{"產品名稱": n, "價格": p, "數量 (件)": q} for (n, p), q in summary.items()]
        
        if results:
            df = pd.DataFrame(results)
            # 排序令報表更整齊
            df = df.sort_values(by=["產品名稱", "價格"])
            
            total_items = df["數量 (件)"].sum()
            st.success(f"✅ 成功提煉！共 {len(df)} 款產品，總計 {total_items} 件。")
            
            # 在網頁顯示表格預覽
            st.dataframe(df, use_container_width=True)
            
            # 將 DataFrame 寫入記憶體中的 Excel 檔案
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name="總數量確認清單")
            excel_data = output.getvalue()
            
            # 提供下載按鈕
            st.download_button(
                label="📥 下載 Excel 總數量確認清單",
                data=excel_data,
                file_name="每日訂單總結.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.error("❌ 找不到符合格式的訂單，請檢查文字內容。")
