import streamlit as st
import pandas as pd
import re
import io

# ==========================================
# 1. 建立「真理法典」：產品價目字典
# ==========================================
PRICE_DICT = {
    "🏆巨大化焦糖布甸撻(4.5寸)": "$138",
    "🏆巨大化焦糖布甸撻(6寸)": "$278",
    "🏆巨大化焦糖布甸撻(8寸)": "$488",
    "杜拜朱古力棉花糖": "$42",
    "原味牛角包": "$28",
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

st.title("📦 每日訂單轉化系統 (終極版)")
st.write("系統已內置最新價目表。請在下方貼上訂單文字，系統將確保零錯誤並自動配對價錢。")

raw_text = st.text_area("📋 貼上訂單文字：", height=300)

if st.button("✨ 轉化為總結清單"):
    if raw_text.strip() == "":
        st.warning("⚠️ 請先貼上訂單內容！")
    else:
        summary = {}
        # 正則表達式捕捉：名稱、(可選價格)、數量
        pattern = re.compile(r'(?:[➥➡🏆‼️⭐️\s]*)(.*?)\s*(?:\$(\d+))?\s*[xX]\s*(\d+)\s*件?')
        
        for match in pattern.finditer(raw_text):
            # 1. 獲取並清理名稱
            raw_name = match.group(1).strip()
            
            # 去除名稱開頭可能殘留的奇怪符號
            clean_name = re.sub(r'^[➥➡🏆‼️⭐️\-\s]+', '', raw_name).strip()
            
            # 2. 獲取數量
            qty = int(match.group(3))
            
            # 3. 獲取價格 (確保零錯誤邏輯)
            if match.group(2):
                # 如果客有寫價錢，就用客寫嘅
                final_price = f"${match.group(2)}"
            else:
                # 如果客無寫，去字典配對
                # 如果字典無呢個產品，為確保唔計錯，顯示需確認
                final_price = PRICE_DICT.get(clean_name, "⚠️需人手確認")
                
            # 將相同名稱同價格嘅產品加埋
            key = (clean_name, final_price)
            summary[key] = summary.get(key, 0) + qty
            
        # 轉換成列表
        results = [{"產品名稱": n, "價格": p, "數量 (件)": q} for (n, p), q in summary.items()]
        
        if results:
            df = pd.DataFrame(results)
            
            # 數量由多到小排序
            df = df.sort_values(by=["數量 (件)", "產品名稱"], ascending=[False, True])
            
            # 確保數字乾淨順序
            df.index = range(1, len(df) + 1)
            
            # 計算總數量
            total_items = df["數量 (件)"].sum()
            
            # ==========================================
            # 在最底加入「總計」行
            # ==========================================
            total_row = pd.DataFrame([{"產品名稱": "📌 總計 (Total)", "價格": "-", "數量 (件)": total_items}], index=[""])
            df_with_total = pd.concat([df, total_row])
            
            st.success(f"✅ 成功提煉！共 {len(df)} 款產品，總計 {total_items} 件。")
            
            # 在網頁顯示表格預覽 (包含總結行)
            st.dataframe(df_with_total, use_container_width=True)
            
            # 將 DataFrame 寫入 Excel
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df_with_total.to_excel(writer, index=True, sheet_name="總數量確認清單")
            excel_data = output.getvalue()
            
            st.download_button(
                label="📥 下載 Excel 總數量確認清單",
                data=excel_data,
                file_name="每日訂單總結_終極版.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.error("❌ 找不到符合格式的訂單，請檢查文字內容。")
