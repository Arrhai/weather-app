import streamlit as st
import requests
import pandas as pd
import openpyxl
import calendar
import time
import os
from datetime import datetime

# --- CẤU HÌNH API ---
APP_KEY = "DD4865E715996E94309514087438AEFA"
API_KEY = "e40b83e4-002f-4109-87b2-2e16096a2b51"
MAC_ADDRESS = "EC:64:C9:EF:D0:61"

# Tên file mẫu (phải để cùng thư mục với app.py)
TEMPLATE_PATH = "Weather Monitoring SAMPLE.xlsm"

# Cấu hình trang web
st.set_page_config(page_title="Weather Report", page_icon="🌤️")
st.title("🌤️ Báo Cáo Thời Tiết Tự Động Dự Án TVP @@@ ")

# --- GIAO DIỆN NHẬP LIỆU ---
st.markdown("### 1. Nhập thông tin thời gian")
col1, col2 = st.columns(2)
with col1:
    current_year = datetime.now().year
    year = st.number_input("Năm", value=current_year, step=1)
with col2:
    month = st.number_input("Tháng (1-12)", value=8, step=1, min_value=1, max_value=12)

# --- XỬ LÝ KHI BẤM NÚT ---
if st.button("🚀 Bắt đầu lấy dữ liệu", type="primary"):
    if not os.path.exists(TEMPLATE_PATH):
        st.error(f"❌ Lỗi: Không tìm thấy file mẫu '{TEMPLATE_PATH}'. Vui lòng tải file này lên server.")
        st.stop()

    # Hiển thị thanh trạng thái xoay xoay
    with st.spinner(f"⏳ Đang tải và xử lý dữ liệu từ API cho tháng {month}/{year}... Vui lòng đợi trong ít phút!"):
        
        # 1. Tải dữ liệu từ API
        last_day = calendar.monthrange(year, month)[1]
        all_rows = []

        for day in range(1, last_day + 1):
            start_date = datetime(year, month, day, 0, 0, 0)
            end_date = datetime(year, month, day, 23, 59, 59)
            params = {
                "application_key": APP_KEY, "api_key": API_KEY, "mac": MAC_ADDRESS,
                "call_back": "rainfall", "cycle_type": "5min",
                "start_date": start_date.strftime("%Y-%m-%d %H:%M:%S"),
                "end_date": end_date.strftime("%Y-%m-%d %H:%M:%S")
            }
            try:
                resp = requests.get("https://api.ecowitt.net/api/v3/device/history", params=params)
                data = resp.json()
                if data.get("code") == 0:
                    rain_list = data.get("data", {}).get("rainfall", {}).get("rain_rate", {}).get("list", {})
                    if isinstance(rain_list, dict):
                        for ts, val in rain_list.items():
                            rate = float(val.get("value", 0)) if isinstance(val, dict) else float(val)
                            all_rows.append([datetime.fromtimestamp(int(ts)), None, None, None, None, None, None, None, None, None, None, None, rate])
            except:
                pass
            time.sleep(1.2) # Giới hạn của API

        if not all_rows:
            st.error(f"❌ Không có dữ liệu mưa cho tháng {month}/{year}.")
            st.stop()

        # 2. Xử lý logic dữ liệu
        all_rows.sort(key=lambda x: x[0])
        df_raw = pd.DataFrame(all_rows)
        df_raw.columns = [f'C{i}' for i in range(df_raw.shape[1])]
        df_raw['C0'] = pd.to_datetime(df_raw['C0'])
        df_raw = df_raw.drop_duplicates(subset=['C0'])

        daily_summary = {}
        for date, group in df_raw.groupby(df_raw['C0'].dt.date):
            rain_rows = group[group['C12'] > 0].copy()
            if not rain_rows.empty:
                periods, total_sec = [], 0
                times = rain_rows['C0'].tolist()
                start_t = prev_t = times[0]
                count_in_period = 1

                for i in range(1, len(times)):
                    curr_t = times[i]
                    if (curr_t - prev_t).total_seconds() > 420: 
                        if count_in_period > 1:
                            periods.append(f"{start_t.strftime('%H:%M')} - {prev_t.strftime('%H:%M')}")
                            total_sec += (prev_t - start_t).total_seconds()
                        start_t, count_in_period = curr_t, 1
                    else:
                        count_in_period += 1
                    prev_t = curr_t

                if count_in_period > 1:
                    periods.append(f"{start_t.strftime('%H:%M')} - {prev_t.strftime('%H:%M')}")
                    total_sec += (prev_t - start_t).total_seconds()

                if periods:
                    daily_summary[date] = {'status': 'Rainy', 'periods': ", ".join(periods), 'hours': round(total_sec/3600, 2)}

        # 3. Ghi vào file Excel mẫu
        try:
            wb = openpyxl.load_workbook(TEMPLATE_PATH, keep_vba=True)
            ws = wb['Weather monitor']
            output_file = f'Weather_Monitoring_T{month:02d}-{year}.xlsm'

            for row in ws.iter_rows(min_row=4, max_row=34, min_col=2, max_col=6):
                for cell in row: cell.value = None

            for day in range(1, last_day + 1):
                d_obj = datetime(year, month, day)
                r = 4 + day - 1
                ws.cell(r, 2).value = d_obj
                ws.cell(r, 2).number_format = 'd-mmm-yy'
                ws.cell(r, 3).value = d_obj.strftime('%a')

                if d_obj.date() in daily_summary:
                    info = daily_summary[d_obj.date()]
                    ws.cell(r, 4).value = info['status']
                    ws.cell(r, 5).value = info['periods']
                    ws.cell(r, 6).value = info['hours']
                else:
                    ws.cell(r, 4).value = "Sunny"

            wb.save(output_file)
            
            st.success(f"✅ HOÀN THÀNH: Báo cáo tháng {month}/{year} đã sẵn sàng!")
            
            # --- TẠO NÚT TẢI FILE XUỐNG ---
            with open(output_file, "rb") as file:
                st.download_button(
                    label="📥 TẢI FILE BÁO CÁO XUỐNG VỀ MÁY",
                    data=file,
                    file_name=output_file,
                    mime="application/vnd.ms-excel.sheet.macroEnabled.12"
                )
                
        except Exception as e:
            st.error(f"❌ Lỗi khi xử lý file Excel: {str(e)}")
