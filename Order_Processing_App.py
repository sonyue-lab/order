import streamlit as st
import pandas as pd
import re
import io

# 🌟 系統底層真理庫 (價目表字典)
PRICE_DICT = {
    "🏆巨大化焦糖布甸撻(4.5寸)": "$138",
    "🏆巨大化焦糖布甸撻(6寸)": "$278",
    "🏆巨大化焦糖布甸撻(8寸)": "$488",
    "🍫杜拜朱古力棉花糖": "$42",
    "🥐原味牛角包": "$28",
    "(L)楊枝甘露": "$62",
    "(L)特濃芝麻": "$58",
    "(L) Tiramisu": "$58",
    "(L)檸檬蛋白": "$58",
    "(L) 士多啤梨吉士": "$62",
    "豆腐米布甸酥": "$42",
    "香蕉Lotus太妃酥": "$42",
    "提拉米蘇酥": "$42",
    "(S)楊枝甘露": "$35",
    "(S)特濃芝麻": "$32",
    "(S)Tiramisu": "$32",
    "(S)⁠檸檬蛋白": "$32",
    "(S) 士多啤梨吉士": "$35",
    "紅白番石榴": "$36",
    "藍莓吉士": "$36",
    "士多啤梨吉士": "$36",
    "抹茶米布甸": "$36",
    "芒果小丸子": "$38",
    "蜜桃冰茶": "$38",
    "奶蓋鐵觀音": "$32",
    "泰式奶茶麻糬": "$32",
    "杜拜朱古力": "$42",
    "三重開心果": "$35",
    "開心果麻糬": "$29",
    "朱古力麻糬": "$29",
    "芝士麻糬": "$27",
    "抹茶麻糬": "$29",
    "焦糖布甸": "$29",
    "蒜香芝士": "$29",
    "焙茶麻糬": "$29"
}

# 設定網頁基本資訊
st.set_page_config(page_title="自動化訂單處理系統", layout="centered")

st.title("📦 每日訂單轉化系統")
st.write("請在下方貼上來自 WhatsApp 或 IG 的訂單文字，系統會自動匹配價錢並生成確認清單。")

# 文字輸入區
raw_text = st.text_area("📋 貼上訂單文字：", height=300)

# 觸發轉化的按鈕
if st.button("✨ 轉化為總結清單"):
    if raw_text.strip() == "":
        st.warning("⚠️ 請先貼上訂單內容！")
    else:
        summary = {}
        # 正則表達式捕捉產品名稱、價格(如有)、數量
        pattern = re.compile(r'(?:➥\s*)?(.*?)\s*(?:\$(\d+))?\s*[xX]\s*(\d+)\s*件')
        
        for match in pattern.finditer(raw_text):
            raw_name = match.group(1).strip()
            
            # 清理名稱前可能殘留嘅奇怪符號 (例如 ➥, ➡, ‼️)，確保對得中字典
            name = re.sub(r'^[➥➡‼️\s]+', '', raw_name).strip()
            
            # 智能配對價錢邏輯
            if match.group(2):
                # 如果客人自己有寫價錢，就用佢寫嘅
                price = f"${match.group(2)}"
            else:
                # 如果無寫，就去字典搵；如果連字典都無，就顯示「需手動確認」
                price = PRICE_DICT.get(name, "需手動確認")
                
            qty = int(match.group(3))
            
            # 用 (名稱, 價格) 作為唯一識別碼
            key = (name, price)
            summary[key] = summary.get(key, 0) + qty
            
        results = [{"產品名稱": n, "價格": p, "數量 (件)": q} for (n, p), q in summary.items()]
        
        if results:
            df = pd.DataFrame(results)
            
            # 💡 環境優化：將數量由多到小排序
            df = df.sort_values(by="數量 (件)", ascending=False)
            
            # 💡 環境優化：重置最左邊嘅 Index，由 1 開始順序
            df.index = range(1, len(df) + 1)
            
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
