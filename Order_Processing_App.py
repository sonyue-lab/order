import streamlit as st
import pandas as pd
import re
import io
from datetime import datetime
from openpyxl.styles import Font, Alignment, Border, Side

# 設定網頁基本資訊
st.set_page_config(page_title="自動化訂單處理系統", layout="centered")

# ==========================================
# 1. 建立價目表字典 (標準名與價格) & 別名對照
# ==========================================
PRICE_MAP = {
    "比利時朱古力(60cm拿破崙)": 128,
    "法式布甸(60cm拿破崙)": 128,
    "朱古力布甸雙重奏(60cm拿破崙)": 188,
    "巨大化焦糖布甸撻(4.5寸)": 138,
    "巨大化焦糖布甸撻(6寸)": 278,
    "巨大化焦糖布甸撻(8寸)": 528,
    "杜拜朱古力棉花糖": 42,
    "原味牛角包": 28,
    "(L)楊枝甘露": 62,
    "(L)特濃芝麻": 58,
    "(L)Tiramisu": 58,
    "(L)檸檬蛋白": 58,
    "(L)士多啤梨吉士": 62,
    "豆腐米布甸酥": 42,
    "香蕉Lotus太妃酥": 42,
    "提拉米蘇酥": 42,
    "(S)楊枝甘露": 35,
    "(S)特濃芝麻": 32,
    "(S)Tiramisu": 32,
    "(S)檸檬蛋白": 32,
    "(S)士多啤梨吉士": 35,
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
    "焙茶麻糬": 29,
    "粟米吉士": 32,
    "香蕉太妃千層撻": 32,
    "煙肉粟米薯仔撻": 29,
    "Oreo黑旋風千層撻": 32,
    "波子青提千層撻": 36,
    "紅桑子開心果麻糬千層撻": 36,
    "提拉米蘇千層撻": 32,
    "流心奶黃金沙麻糬": 35,
    "黑松露巴馬火腿芝士": 35,
    "特濃黑芝麻湯圓流心": 35,
    "雙重花生湯圓流心": 35,
    "紫菜肉鬆芋泥麻糬": 35,
    "楓秋栗香": 35
}

# 別名對應標準名稱（解決客人或套餐展開時加上「撻」、「比利時」等字眼）
ALIAS_MAP = {
    "Oreo黑旋風": "Oreo黑旋風千層撻",
    "Oreo黑旋風撻": "Oreo黑旋風千層撻",
    "波子青提": "波子青提千層撻",
    "波子青提撻": "波子青提千層撻",
    "紅桑子開心果麻糬": "紅桑子開心果麻糬千層撻",
    "紅桑子開心果麻糬撻": "紅桑子開心果麻糬千層撻",
    "紅桑子開心果撻": "紅桑子開心果麻糬千層撻",
    "提拉米蘇撻": "提拉米蘇千層撻",
    "焦糖布甸撻": "焦糖布甸",
    "開心果麻糬撻": "開心果麻糬",
    "開心果流心麻糬撻": "開心果麻糬",
    "比利時朱古力麻糬撻": "朱古力麻糬",
    "比利時朱古力麻糬": "朱古力麻糬",
    "朱古力麻糬撻": "朱古力麻糬",
    "朱古力流心麻糬撻": "朱古力麻糬",
    "焙茶麻糬撻": "焙茶麻糬",
    "焙茶流心麻糬撻": "焙茶麻糬",
    "抹茶麻糬撻": "抹茶麻糬",
    "抹茶流心麻糬撻": "抹茶麻糬",
    "芝士麻糬撻": "芝士麻糬",
    "流心芝士麻糬撻": "芝士麻糬",
    "黑芝麻湯圓流心撻": "特濃黑芝麻湯圓流心",
    "黑芝麻湯圓流心": "特濃黑芝麻湯圓流心",
    "特濃黑芝麻湯圓流心撻": "特濃黑芝麻湯圓流心",
    "紫菜肉鬆芋泥麻糬撻": "紫菜肉鬆芋泥麻糬",
    "楓秋栗香撻": "楓秋栗香",
    "栗香撻": "楓秋栗香",
    "黑松露巴馬火腿芝士撻": "黑松露巴馬火腿芝士",
    "雙重花生湯圓流心撻": "雙重花生湯圓流心",
    "三重特濃開心果撻": "三重開心果",
    "三重開心果撻": "三重開心果",
    "杜拜朱古力脆皮流心撻": "杜拜朱古力",
    "杜拜朱古力撻": "杜拜朱古力",
    "粟米吉士撻": "粟米吉士",
    "蒜香芝士撻": "蒜香芝士",
    "巨大化焦糖布甸撻": "巨大化焦糖布甸撻(4.5寸)",
    "4.5寸焦糖布甸撻": "巨大化焦糖布甸撻(4.5寸)",
    "6寸焦糖布甸撻": "巨大化焦糖布甸撻(6寸)",
    "8寸焦糖布甸撻": "巨大化焦糖布甸撻(8寸)",
    "比利時朱古力60cm": "比利時朱古力(60cm拿破崙)",
    "法式布甸60cm": "法式布甸(60cm拿破崙)",
    "法式布甸拿破崙": "法式布甸(60cm拿破崙)",
    "朱古力布甸雙重奏": "朱古力布甸雙重奏(60cm拿破崙)",
    "經典原味牛角包": "原味牛角包",
    "豆腐米布甸": "豆腐米布甸酥",
    "香蕉Lotus太妃": "香蕉Lotus太妃酥",
    "提拉米蘇": "提拉米蘇酥",
    "楊枝甘露": "(L)楊枝甘露",
    "大楊枝甘露": "(L)楊枝甘露",
    "特濃芝麻": "(L)特濃芝麻",
    "大特濃芝麻": "(L)特濃芝麻",
    "Tiramisu": "(L)Tiramisu",
    "提拉米蘇拿破崙": "(L)Tiramisu",
    "檸檬蛋白": "(L)檸檬蛋白",
    "大檸檬蛋白": "(L)檸檬蛋白",
    "士多啤梨拿破崙": "(L)士多啤梨吉士",
    "小楊枝甘露": "(S)楊枝甘露",
    "小特濃芝麻": "(S)特濃芝麻",
    "小Tiramisu": "(S)Tiramisu",
    "小檸檬蛋白": "(S)檸檬蛋白",
    "小士多啤梨吉士": "(S)士多啤梨吉士"
}

def clean_key(name):
    return re.sub(r'[^\w\u4e00-\u9fff\(\)\.]', '', name).lower()

# 建立快速標準化對照表（包含標準名及所有別名）
PRICE_LOOKUP = {clean_key(k): (k, v) for k, v in PRICE_MAP.items()}
for alias, std_name in ALIAS_MAP.items():
    if std_name in PRICE_MAP:
        PRICE_LOOKUP[clean_key(alias)] = (std_name, PRICE_MAP[std_name])

# ==========================================
# 2. 系統介面與即時運作邏輯
# ==========================================
st.title("📦 每日訂單即時轉化系統")

col1, col2 = st.columns([1, 2])
with col1:
    default_date = datetime.today()
    order_date = st.date_input("📅 訂單日期（若文字含日期將自動識別）", default_date)

raw_text = st.text_area(
    "📋 貼上 Google Sheet 原始訂單文字（貼上後會即刻自動處理）：", 
    height=250,
    placeholder="貼上文字後點擊空白處或按 Ctrl+Enter，即刻自動統計件數並輸出 Excel..."
)

if raw_text.strip():
    clean_text = raw_text.strip()
    
    # --- 嘗試從文字讀取日期 (例如 1/9) ---
    date_match = re.search(r'(\d{1,2})[/.-](\d{1,2})', clean_text)
    if date_match:
        d, m = map(int, date_match.groups())
        current_date_obj = datetime(order_date.year, m, d)
        date_prefix = f"{d}/{m}"
    else:
        current_date_obj = order_date
        date_prefix = f"{order_date.day}/{order_date.month}"

    # --- A. 處理 WhatsApp 專用排版（保留內部原有分行及空行）---
    t_wa = clean_text.replace('""', '"')
    lines = t_wa.split('\n')
    
    formatted_blocks = []
    current_block = []
    
    for line in lines:
        cleaned_line = line.strip()
        if cleaned_line == '"':
            if current_block:
                formatted_blocks.append(current_block)
                current_block = []
            continue
            
        if re.match(r'^"?\s*\d{1,2}/\d{1,2}', cleaned_line) and current_block:
            formatted_blocks.append(current_block)
            current_block = []
            
        line_content = re.sub(r'^"|"$', '', line.rstrip())
        current_block.append(line_content)
        
    if current_block:
        formatted_blocks.append(current_block)
        
    output_lines = [f"{date_prefix} Order"]
    for block in formatted_blocks:
        output_lines.append("-------------------------------------")
        while block and not block[0].strip():
            block.pop(0)
        while block and not block[-1].strip():
            block.pop()
        output_lines.extend(block)
    output_lines.append("-------------------------------------")
    
    formatted_wa_text = "\n".join(output_lines)
    
    # --- B. 嚴謹解析每行生產件數 ---
    summary = {}
    
    ignore_keywords = [
        "出貨時間", "預計到達", "地址", "取貨人姓名", "電話", "whatsapp", 
        "取貨方式", "自取地點", "停車場費", "thank you", "插牌", "獨立包裝", 
        "朱古力牌", "蠟燭", "套餐以外", "放一盒", "總計", "指定收貨時間"
    ]
    
    item_pattern = re.compile(r'^(?:➥\s*)?(.*?)(?:\$(\d+[\d,]*))?\s*[xX*×]\s*(\d+)\s*(?:件|個)?$')
    
    for line in clean_text.split('\n'):
        line_str = line.strip().strip('"').strip()
        if not line_str or line_str.startswith("=") or line_str.startswith("-"):
            continue
            
        if re.match(r'^\d{1,2}/\d{1,2}', line_str):
            continue
            
        line_lower = line_str.lower()
        if any(k in line_lower for k in ignore_keywords):
            continue
            
        if re.search(r'【\s*SET\b', line_str, re.IGNORECASE) or "盒" in line_str:
            continue
            
        match = item_pattern.match(line_str)
        if match:
            raw_name = match.group(1).strip()
            raw_name = re.sub(r'^[➥➡🏆‼️⭐️🚩🧩🍫🥐🈯️❓•\-\s]+', '', raw_name).strip()
            
            if not raw_name:
                continue
                
            qty = int(match.group(3))
            
            # 標準化名稱與價格對照
            ck = clean_key(raw_name)
            if ck in PRICE_LOOKUP:
                std_name, std_price = PRICE_LOOKUP[ck]
                price = int(match.group(2).replace(',', '')) if match.group(2) else std_price
            else:
                std_name = raw_name
                price = int(match.group(2).replace(',', '')) if match.group(2) else "⚠️ 需核對"
                
            key = (std_name, price)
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
            
            max_length = max(len(str(cell.value or '')) for cell in worksheet['A'])
            worksheet.column_dimensions['A'].width = max(max_length * 2.2, 16)
            worksheet.column_dimensions['B'].width = 12
            worksheet.column_dimensions['C'].width = 14
            worksheet.views.sheetView[0].showGridLines = True
            
        excel_data = output.getvalue()
        
        st.success(f"⚡ 已即時轉化！總生產件數：{total_items} 件")
        
        st.download_button(
            label="📥 點擊下載 Excel 報表",
            data=excel_data,
            file_name=f"訂單總結_{current_date_obj.strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
        
        col_prev1, col_prev2 = st.columns([1, 1])
        with col_prev1:
            st.markdown("### 📊 生產清單預覽")
            st.dataframe(df, use_container_width=True, hide_index=True)
            
        with col_prev2:
            st.markdown("### 📱 WhatsApp 格式")
            st.code(formatted_wa_text, language='text')
    else:
        st.warning("⚠️ 找不到符合格式的產品訂單，請檢查內容。")
