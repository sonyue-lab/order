import streamlit as st
import pandas as pd
import re
import io
from datetime import datetime
from openpyxl.styles import Font, Alignment

# 設定網頁基本資訊
st.set_page_config(page_title="自動化訂單處理系統", layout="centered")

# ==========================================
# 1. 建立「真理原型」：絕對準確的價目表字典 (純數字)
# ==========================================
PRICE_MAP = {
    "巨大化焦糖布甸撻(4.5寸)": 138,
    "巨大化焦糖布甸撻(6寸)": 278,
    "巨大化焦糖布甸撻(8寸)": 488,
    "杜拜朱古力棉花糖": 42,
    "原味牛角包": 28,
    "(l)楊枝甘露": 62,
    "(l)特濃芝麻": 58,
    "(l)tiramisu": 58,
    "(l)檸檬蛋白": 58,
    "(l)士多啤梨吉士": 62,
    "豆腐米布甸酥": 42,
    "香蕉lotus太妃酥": 42,
    "提拉米蘇酥": 42,
    "(s)楊枝甘露": 35,
    "(s)特濃芝麻": 32,
    "(s)tiramisu": 32,
    "(s)檸檬蛋白": 32,
    "(s)士多啤梨吉士": 35,
    "紅白番石榴": 36,
    "藍莓吉士": 36,
    "士多啤梨吉士": 36, 
    "抹茶米布甸": 36,
    "芒果小丸子": 38,
    "蜜桃冰茶": 38,
    "奶蓋鐵觀音": 32,
    "泰式奶茶麻糬": 32,
    "杜拜朱古力": 42,
    "三重開心果": 35,
    "開心果麻糬": 29,
    "朱古力麻糬": 29,
    "芝士麻糬": 27,
    "抹茶麻糬": 29,
    "焦糖布甸": 29,
    "蒜香芝士": 29,
    "焙茶麻糬": 29
}

def get_matched_price(raw_name):
    clean_name = re.sub(r'[^\w\u4e00-\u9fff\(\)]', '', raw_name).lower()
    if clean_name in PRICE_MAP:
        return PRICE_MAP[clean_name]
    else:
        return "⚠️ 需核對"

# ==========================================
# 2. 系統介面與運作邏輯
# ==========================================
st.title("📦 每日訂單絕對精準轉化系統")

col1, col2 = st.columns([1, 2])
with col1:
    order_date = st.date_input("📅 選擇訂單日期", datetime.today())

raw_text = st.text_area("📋 貼上來自 Google Sheet 的原始訂單文字：", height=200)

if st.button("✨ 轉化並生成報表與 WhatsApp 格式"):
    if raw_text.strip() == "":
        st.warning("⚠️ 請先貼上訂單內容！")
    else:
        # --- A. 處理 WhatsApp 專用排版 ---
        clean_text = raw_text.strip()
        
        clean_text = re.sub(r'^"|"$', '', clean_text)
        clean_text = clean_text.replace('"\n"', '\n')
        clean_text = clean_text.replace('""', '"')
        
        clean_text = re.sub(r'-{10,}\n?', '', clean_text)
        
        date_prefix = f"{order_date.day}/{order_date.month}"
        formatted_lines = []
        
        for line in clean_text.split('\n'):
            if line.strip() == '"':
                continue
                
            if re.match(r'^\d{1,2}/\d{1,2}', line.strip()):
                formatted_lines.append("-------------------------------------")
                
            formatted_lines.append(line)
            
        formatted_wa_text = f"{date_prefix} Order\n" + "\n".join(formatted_lines) + "\n-------------------------------------"
        
        # --- B. 處理數據統計 ---
        summary = {}
        pattern = re.compile(r'(?:➥\s*)?(.*?)\s*(?:\$(\d+))?\s*[xX]\s*(\d+)\s*件')
        
        for match in pattern.finditer(clean_text):
            display_name = re.sub(r'^[➥➡🏆‼️⭐️🚩🧩\s]+', '', match.group(1).strip())
            
            display_name_lower = display_name.lower()
            if any(keyword in display_name_lower for keyword in ["獨立包裝", "thank you", "插牌", "朱古力牌", "蠟燭"]):
                continue
            
            if match.group(2):
                price = int(match.group(2))
            else:
                price = get_matched_price(display_name)
                
            qty = int(match.group(3))
            key = (display_name, price)
            summary[key] = summary.get(key, 0) + qty
            
        results = [{"產品名稱": n, "價格": p, "數量 (件)": q} for (n, p), q in summary.items()]
        
        if results:
            df = pd.DataFrame(results)
            df = df.sort_values(by="數量 (件)", ascending=False)
            
            total_items = df["數量 (件)"].sum()
            total_row = pd.DataFrame([{"產品名稱": "🧾 總計", "價格": "-", "數量 (件)": total_items}])
            df = pd.concat([df, total_row], ignore_index=True)
            
            # --- C. 匯出極致格式化 Excel ---
            output = io.BytesIO()
            sheet_name = f"{order_date.strftime('%m-%d')}訂單總結"
            
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, startrow=1, sheet_name=sheet_name)
                worksheet = writer.sheets[sheet_name]
                
                # A1 輸出純日期格式，無粗體，靠左
                worksheet['A1'] = f"{order_date.day}/{order_date.month}/{order_date.year}"
                worksheet['A1'].font = Font(name="HP Simplified Jpan Light", size=11, bold=False)
                worksheet['A1'].alignment = Alignment(horizontal='left')
                
                custom_font = Font(name="HP Simplified Jpan Light", size=11)
                
                # 內容格式化
                for row in worksheet.iter_rows(min_row=2, max_row=worksheet.max_row, min_col=1, max_col=3):
                    for cell in row:
                        cell.font = custom_font
                        if cell.column == 2:  
                            cell.alignment = Alignment(horizontal='center')
                            if isinstance(cell.value, (int, float)):
                                cell.number_format = '"$"#,##0'
                
                # 自動計算並調整 A 欄 (產品名稱) 嘅欄闊
                max_length = 0
                for cell in worksheet['A']:
                    try:
                        # 中文字元較闊，所以將字數乘大約 2.2 倍作為欄闊基準
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                worksheet.column_dimensions['A'].width = max_length * 2.2
                                
            excel_data = output.getvalue()
            
            st.success("✅ 計算與排版完成！")
            st.markdown("### 📱 WhatsApp 專用格式 (已自動清理引號及加入分隔線)")
            st.code(formatted_wa_text, language='text')
            
            st.markdown(f"### 📅 數據預覽：")
            st.dataframe(df, use_container_width=True, hide_index=True)
            
            st.download_button(
                label="📥 下載完美排版 Excel 總數量確認清單",
                data=excel_data,
                file_name=f"訂單總結_{order_date.strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.error("❌ 找不到符合格式的產品訂單，請檢查文字內容。")
