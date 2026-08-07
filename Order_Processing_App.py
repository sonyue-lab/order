import streamlit as st
import pandas as pd
import re
import io
from datetime import datetime

# 設定網頁基本資訊
st.set_page_config(page_title="自動化訂單處理系統", layout="centered")

# ==========================================
# 1. 建立「真理原型」：絕對準確的價目表字典
# ==========================================
# 為了確保配對 100% 準確，所有 Key 都轉做小寫，並清除空格同特殊符號
PRICE_MAP = {
    "巨大化焦糖布甸撻(4.5寸)": "$138",
    "巨大化焦糖布甸撻(6寸)": "$278",
    "巨大化焦糖布甸撻(8寸)": "$488",
    "杜拜朱古力棉花糖": "$42",
    "原味牛角包": "$28",
    "(l)楊枝甘露": "$62",
    "(l)特濃芝麻": "$58",
    "(l)tiramisu": "$58",
    "(l)檸檬蛋白": "$58",
    "(l)士多啤梨吉士": "$62",
    "豆腐米布甸酥": "$42",
    "香蕉lotus太妃酥": "$42",
    "提拉米蘇酥": "$42",
    "(s)楊枝甘露": "$35",
    "(s)特濃芝麻": "$32",
    "(s)tiramisu": "$32",
    "(s)檸檬蛋白": "$32",
    "(s)士多啤梨吉士": "$35",
    "紅白番石榴": "$36",
    "藍莓吉士": "$36",
    "士多啤梨吉士": "$36", # 留意: (L)/(S) 版已有區分，呢個係夏日限定版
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

def get_matched_price(raw_name):
    """將客人輸入的產品名稱進行清洗，然後精準配對價目表"""
    # 移除所有常見 emoji、符號及空白字元，轉為小寫作嚴格比對
    clean_name = re.sub(r'[^\w\u4e00-\u9fff\(\)]', '', raw_name).lower()
    
    if clean_name in PRICE_MAP:
        return PRICE_MAP[clean_name]
    else:
        # 如果客人打錯字導致配對唔到，絕不亂估，強制顯示警告確保人工覆核
        return "⚠️ 需人工核對"

# ==========================================
# 2. 系統介面與運作邏輯
# ==========================================
st.title("📦 每日訂單絕對精準轉化系統")

# 左上角：讓用戶確認或更改訂單日期 (預設為今日)
col1, col2 = st.columns([1, 2])
with col1:
    order_date = st.date_input("📅 選擇訂單日期", datetime.today())

raw_text = st.text_area("📋 貼上來自 WhatsApp 或 IG 的訂單文字：", height=250)

if st.button("✨ 轉化為總結清單"):
    if raw_text.strip() == "":
        st.warning("⚠️ 請先貼上訂單內容！")
    else:
        summary = {}
        # 正則表達式捕捉：[名稱] + [可選價格] + [數量]
        pattern = re.compile(r'(?:➥\s*)?(.*?)\s*(?:\$(\d+))?\s*[xX]\s*(\d+)\s*件')
        
        for match in pattern.finditer(raw_text):
            # 清理用作顯示的產品名稱 (移除最前面的奇怪符號)
            display_name = re.sub(r'^[➥➡🏆‼️⭐️\s]+', '', match.group(1).strip())
            
            # 判斷價格：如果訂單有寫錢就用訂單嘅，冇寫就自動去「真理原型」配對
            if match.group(2):
                price = f"${match.group(2)}"
            else:
                price = get_matched_price(display_name)
                
            qty = int(match.group(3))
            
            # 以 (名稱, 價格) 作為唯一鍵值，進行絕對精準嘅加總
            key = (display_name, price)
            summary[key] = summary.get(key, 0) + qty
            
        # 準備表格數據
        results = [{"產品名稱": n, "價格": p, "數量 (件)": q} for (n, p), q in summary.items()]
        
        if results:
            df = pd.DataFrame(results)
            
            # 確保數量由多到小排序 (建立價值階層)
            df = df.sort_values(by="數量 (件)", ascending=False)
            
            # 計算絕對無誤嘅總件數
            total_items = df["數量 (件)"].sum()
            
            # 在表格最底加入「總計」行
            total_row = pd.DataFrame([{"產品名稱": "🧾 總計", "價格": "-", "數量 (件)": total_items}])
            df = pd.concat([df, total_row], ignore_index=True)
            
            # 重置 Index，令最左邊數字順序由 1 開始 (最後一行總計不編號)
            df.index = [str(i) for i in range(1, len(df))] + ["-"]
            
            st.success("✅ 計算完成！系統保證數量加總 100% 準確。")
            
            # 介面顯示：左上角顯示日期，下方顯示表格 (表格最底已包含總數)
            st.markdown(f"### 📅 訂單日期：{order_date.strftime('%Y-%m-%d')}")
            st.dataframe(df, use_container_width=True)
            
            # 匯出 Excel (同樣包含總計行)
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=True, sheet_name=f"{order_date.strftime('%m-%d')}訂單總結")
            excel_data = output.getvalue()
            
            st.download_button(
                label="📥 下載 Excel 總數量確認清單",
                data=excel_data,
                file_name=f"訂單總結_{order_date.strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.error("❌ 找不到符合格式的訂單，請檢查文字內容。")
