import streamlit as st
import pandas as pd
import re
import io
from datetime import datetime
from openpyxl.styles import Font, Alignment, Border, Side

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
# 2. 系統介面與即時運作邏輯
# ==========================================
st.title("📦 每日訂單即時轉化系統")

col1, col2 = st.columns([1, 2])
with col1:
    default_date = datetime.today()
    order_date = st.date_input("📅 訂單日期（若文字含日期將自動覆蓋）", default_date)

raw_text = st.text_area(
    "📋 貼上訂單文字（貼上後會即刻自動處理）：", 
    height=200,
    placeholder="貼上文字後點擊空白處或按 Ctrl+Enter，即刻自動生成 Excel..."
)

# 只要有輸入文字，立即自動執行
if raw_text.strip():
    clean_text = raw_text.strip()
    
    # --- 自動嘗試從首行讀取日期 (例如 2/9/2026) ---
    first_line = clean_text.split('\n')[0].strip()
    date_match = re.match(r'^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$', first_line)
    if date_match:
        d, m, y = map(int, date_match.groups())
        try:
            current_date_obj = datetime(y, m, d)
        except ValueError:
            current_date_obj = order_date
    else:
        current_date_obj = order_date

    # --- A. 處理 WhatsApp 專用排版 ---
    clean_text = re.sub(r'^"|"$', '', clean_text)
    clean_text = clean_text.replace('"\n"', '\n')
    clean_text = clean_text.replace('""', '"')
    clean_text = re.sub(r'-{10,}\n?', '', clean_text)
    
    date_prefix = f"{current_date_obj.day}/{current_date_obj.month}"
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
    pattern = re.compile(r'(?:➥\s*)?(.*?)\s*(?:\$(\d+))?\s*[xX\s]\s*(\d+)\s*件?')
    
    for line in clean_text.split('\n'):
        line_str = line.strip()
        if not line_str or line_str.startswith("-") or "總計" in line_str or "產品名稱" in line_str or re.match(r'^\d{1,2}/\d{1,2}', line_str):
            continue
            
        # 匹配常規訂單行
        match = pattern.search(line_str)
        if match:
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
        else:
            # 備用：支援空格分欄純文字格式（如：開心果麻糬 $29 19）
            parts = re.split(r'\s+', line_str)
            if len(parts) >= 3 and parts[-1].isdigit():
                display_name = " ".join(parts[:-2])
                price_val = parts[-2].replace('$', '')
                price = int(price_val) if price_val.isdigit() else get_matched_price(display_name)
                qty = int(parts[-1])
                key = (display_name, price)
                summary[key] = summary.get(key, 0) + qty
        
    results = [{"產品名稱": n, "價格": p, "數量 (件)": q} for (n, p), q in summary.items()]
    
    if results:
        df = pd.DataFrame(results)
        df = df.sort_values(by="數量 (件)", ascending=False)
        
        total_items = df["數量 (件)"].sum()
        total_row = pd.DataFrame([{"產品名稱": "🧾 總計", "價格": "-", "數量 (件)": total_items}])
        df = pd.concat([df, total_row], ignore_index=True)
        
        # --- C. 匯出 Excel ---
        output = io.BytesIO()
        sheet_name = f"{current_date_obj.strftime('%m-%d')}訂單總結"
        
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, startrow=1, sheet_name=sheet_name)
            worksheet = writer.sheets[sheet_name]
            
            # A1 輸出純日期格式
            worksheet['A1'] = f"{current_date_obj.day}/{current_date_obj.month}/{current_date_obj.year}"
            worksheet['A1'].font = Font(name="HP Simplified Jpan Light", size=11, bold=False)
            worksheet['A1'].alignment = Alignment(horizontal='left')
            
            custom_font = Font(name="HP Simplified Jpan Light", size=11)
            thin_border = Border(
                left=Side(style='thin', color='D9D9D9'),
                right=Side(style='thin', color='D9D9D9'),
                top=Side(style='thin', color='D9D9D9'),
                bottom=Side(style='thin', color='D9D9D9')
            )
            
            # 格式化儲存格
            for row in worksheet.iter_rows(min_row=1, max_row=worksheet.max_row, min_col=1, max_col=3):
                for cell in row:
                    if cell.row > 1:
                        cell.font = custom_font
                    cell.border = thin_border
                    if cell.column == 2:  
                        cell.alignment = Alignment(horizontal='center')
                        if isinstance(cell.value, (int, float)):
                            cell.number_format = '"$"#,##0'
                    elif cell.column == 3 and cell.row > 1:
                        cell.alignment = Alignment(horizontal='right')
            
            # 自動計算 A 欄寬度
            max_length = max(len(str(cell.value or '')) for cell in worksheet['A'])
            worksheet.column_dimensions['A'].width = max(max_length * 2.2, 16)
            worksheet.column_dimensions['B'].width = 12
            worksheet.column_dimensions['C'].width = 14
            
            worksheet.views.sheetView[0].showGridLines = True
            
        excel_data = output.getvalue()
        
        st.success("⚡ 已即時完成轉化！")
        
        # 下載按鈕置頂/醒目顯示
        st.download_button(
            label="📥 點擊下載 Excel 報表",
            data=excel_data,
            file_name=f"訂單總結_{current_date_obj.strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
        
        col_prev1, col_prev2 = st.columns([1, 1])
        with col_prev1:
            st.markdown("### 📊 數據預覽")
            st.dataframe(df, use_container_width=True, hide_index=True)
            
        with col_prev2:
            st.markdown("### 📱 WhatsApp 格式")
            st.code(formatted_wa_text, language='text')
    else:
        st.warning("⚠️ 暫時搵唔到符合格式嘅產品資料，請檢查文字內容。")
