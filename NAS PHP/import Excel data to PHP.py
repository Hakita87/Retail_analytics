import pandas as pd
import pymysql
from sqlalchemy import create_engine
import datetime
import numpy as np
from sqlalchemy import create_engine, text

# =====================================================================
# 1. CẤU HÌNH KẾT NỐI DATABASE VỀ CON NAS SYNOLOGY
# =====================================================================
# Địa chỉ IP nội bộ tại nhà. Nếu ra quán cafe bro đổi thành 'henryhuy.synology.me' nhen!
DB_URL = 'mysql+pymysql://root:Kingqueensun87@198.162.1.210:3306/xiaomi_retail_db'
engine = create_engine(DB_URL)

# =====================================================================
# 🛠️ HÀM BỔ TRỢ: CHUYỂN ĐỔI NGÀY THÁNG TỪ HỆ THỐNG PHP / EXCEL
# =====================================================================
def parse_excel_date(series):
    """
    Xử lý thông minh các kiểu ngày tháng: dạng chữ (Mm/dd/yyyy),
    dạng số Float của Excel (46094.13) hoặc các ô trống (0, NaT, 1899-12-31).
    """
    s_str = series.fillna('').astype(str).str.strip()
    result = []
    for val in s_str:
        if val in ['', '0', '1899-12-31', '1899-12-30', 'nan', 'NaT', '0.0']:
            result.append(None)
            continue
        try:
            # Trường hợp là số Float của Excel (Ví dụ hệ thống PHP xuất ra: 46094.138)
            if val.replace('.', '', 1).isdigit():
                float_val = float(val)
                dt = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(float_val))
                result.append(dt)
            else:
                # Trường hợp là chuỗi ngày tháng thông thường
                dt = pd.to_datetime(val, errors='coerce').date()
                if pd.isnull(dt):
                    result.append(None)
                else:
                    result.append(dt)
        except:
            result.append(None)
            
    return pd.Series(result)

# =====================================================================
# 👥 FUNCTION 1: XỬ LÝ NHÂN SỰ GỐC & LƯU VẾT LỊCH SỬ THEO THÁNG
# =====================================================================
def upload_staff_and_history(file_path, target_month):
    print(f"⏳ 1/3. Đang đọc file Excel Staff và tạo lịch sử cho tháng {target_month}...")
    # Đọc trực tiếp file Excel và chỉ định rõ tên Sheet
    df = pd.read_excel(file_path, sheet_name='QueryPC')
    df.columns = df.columns.str.strip()
    
    # --- PHẦN A: CẬP NHẬT THÔNG TIN GỐC KHÔNG ĐỔI (T_STAFF_MASTER) ---
    df_master = pd.DataFrame()
    df_master['User_Code'] = df['User Code'].astype(str).str.strip()
    df_master['Staff_Name'] = df['Promoter Name'].fillna(df['Name'])
    df_master['Email'] = df['Mi iD'].fillna('')
    df_master['Phone'] = df['Sđt'].fillna('').astype(str).str.strip()
    df_master['Gender'] = df['Giới tính'].fillna('Others')
    df_master['Shirt_Size'] = df['Size áo'].fillna('L')
    df_master['CCCD'] = df['Cccd'].fillna('').astype(str).str.strip()
    
    # Loại bỏ trùng lặp mã nhân viên để làm sạch danh sách gốc
    df_master = df_master.drop_duplicates(subset=['User_Code'])
    
    df_master.to_sql('T_STAFF_MASTER', con=engine, if_exists='replace', index=False)
    print("  ↳ ✓ Đã cập nhật xong thông tin gốc T_STAFF_MASTER.")

    # --- PHẦN B: TRÍCH XUẤT LƯU VẾT BIẾN ĐỘNG THEO THÁNG (T_STAFF_HISTORY) ---
    df_history = pd.DataFrame()
    df_history['User_Code'] = df['User Code'].astype(str).str.strip()
    df_history['Report_Month'] = target_month
    df_history['Store_Code'] = df['Store code'].fillna('').astype(str).str.strip()
    df_history['PC_Status'] = df['PC Stt at store'].fillna('Working')
    df_history['PC_Title'] = df['PC Temp'].fillna('PC Official')
    df_history['Account_Status'] = df['Account Status'].fillna('Enabled_Users')
    
    # Ép kiểu ngày tháng siêu chuẩn, né lỗi ngày 1899 rác
    df_history['Start_Date'] = parse_excel_date(df['Start date (Mm/dd/yyyy)'])
    df_history['End_Date'] = parse_excel_date(df['Endate'])
    df_history['Transfer_Date'] = parse_excel_date(df['Transfer Date'])
    
    # Xóa lịch sử tháng cũ của chính tháng đó trước khi append (tránh trùng khóa chính khi chạy lại)
    with engine.connect() as conn:
        conn.execute(text(f"DELETE FROM T_STAFF_HISTORY WHERE Report_Month = '{target_month}'"))
        
    df_history.to_sql('T_STAFF_HISTORY', con=engine, if_exists='append', index=False)
    print(f"  ↳ ✓ Đã lưu vết snapshot lịch sử nhân sự vào T_STAFF_HISTORY!")


# =====================================================================
# 🗺️ FUNCTION 2: XỬ LÝ BẢN ĐỒ SHOP & TỰ ĐỘNG BỐC DỮ LIỆU CAPA ĐỘNG
# =====================================================================
def upload_retail_mapping(file_path, target_month):
    print(f"⏳ 2/3. Đang đọc file Excel Retail Mapping cho tháng {target_month}...")
    df = pd.read_excel(file_path, sheet_name='Retail_Mapping')
    df.columns = df.columns.str.strip()
    
    df_clean = pd.DataFrame()
    df_clean['Store_Code'] = df['Store Code'].astype(str).str.strip()
    df_clean['Report_Month'] = target_month
    df_clean['RMS_Code'] = df['RMS code'].fillna('')
    df_clean['Store_Name'] = df['Store name']
    df_clean['Channel_Type'] = df['Channel Type']
    df_clean['Channel_Group'] = df['Channel Group']
    df_clean['Region'] = df['Region']
    df_clean['Sub_Region'] = df['Sub Regions']
    df_clean['Province'] = df['Province']
    df_clean['District'] = df['District']
    df_clean['Sales_Supervisor'] = df['Sales Supervisor/Regional Sales']
    df_clean['Area_Sale_Manager'] = df['Area Sale Manager']
    df_clean['RRM'] = df['RRM']
    df_clean['Store_Grade'] = df['Store Grade'].fillna('D')
    df_clean['PC_Shop_Act'] = df['PC Shop Act']
    
    # 🎯 Cơ chế tự tìm cột CAPA động hằng tháng:
    year_short = target_month[2:4] # Lấy '26'
    month_obj = datetime.datetime.strptime(target_month, "%Y-%m")
    month_short = month_obj.strftime('%b') # Lấy viết tắt tiếng Anh ví dụ 'May'
    
    capa_target_1 = f"Capa {month_short}{year_short}"  # Capa May26
    capa_target_2 = f"CAPA {month_short}{year_short}"  # CAPA May26
    capa_target_3 = f"Capa {month_short}25"           # Dự phòng data thô của bro đang xài năm 25
    capa_target_4 = f"CAPA {month_short}25"
    
    capa_col_found = None
    for col in [capa_target_1, capa_target_2, capa_target_3, capa_target_4]:
        if col in df.columns:
            capa_col_found = col
            break
            
    if capa_col_found:
        df_clean['CAPA_Value'] = df[capa_col_found].fillna(0).astype(int)
        print(f"  ↳ 🔍 Tự động phát hiện và bốc dữ liệu từ cột: [{capa_col_found}]")
    else:
        alt_cols = [c for c in df.columns if 'capa' in c.lower() and month_short.lower() in c.lower()]
        if alt_cols:
            df_clean['CAPA_Value'] = df[alt_cols[0]].fillna(0).astype(int)
            print(f"  ↳ 🔍 Nhận diện cột thay thế: [{alt_cols[0]}]")
        else:
            df_clean['CAPA_Value'] = 0
            print(f"  ↳ ⚠️ CẢNH BÁO: Không tìm thấy cột Target CAPA cho tháng {month_short}, gán tạm = 0")

    # Xóa dữ liệu snapshot cũ của tháng báo cáo trước khi nạp nối tiếp
    with engine.connect() as conn:
        conn.execute(text(f"DELETE FROM T_RETAIL_MAPPING WHERE Report_Month = '{target_month}'"))
        
    df_clean.to_sql('T_RETAIL_MAPPING', con=engine, if_exists='append', index=False)
    print(f"  ↳ ✓ Đã lưu trữ thành công Retail Mapping tháng {target_month} lên NAS!")


# =====================================================================
# 📦 FUNCTION 3: GỘP 2 NGUỒN DOANH SỐ SO & LỌC TRÙNG (UPDATE NEW ONLY)
# =====================================================================
def upload_so_data_new_only(file_so_path):
    print("⏳ 3/3. Đang đọc file Excel SO, gộp nguồn PC + NonPC và quét lọc trùng...")
    # Đọc song song 2 sheet khác nhau trong cùng 1 file Excel SO gốc
    df_pc = pd.read_excel(file_so_path, sheet_name='SO_PC')
    df_npc = pd.read_excel(file_so_path, sheet_name='SO_NonPC')
    
    df_pc.columns = df_pc.columns.str.strip()
    df_npc.columns = df_npc.columns.str.strip()
    
    list_clean = []
    
    # 🎯 Bước A: Chuẩn hóa dữ liệu từ Sheet SO_PC
    print("  ↳ Đang dọn dẹp dữ liệu Kênh có PC...")
    for _, row in df_pc.iterrows():
        list_clean.append({
            'Order_ID': str(row['ID']).strip(),
            'Sales_Day': pd.to_datetime(row['Sales Day']).date(),
            'Store_Code': str(row['Store Code']).strip(),
            'Salesman_MID': str(row['Salesman MID']).strip() if pd.notnull(row['Salesman MID']) else None,
            'Product_ID': str(row['Product ID']).strip(),
            'SKU_Name': row['SKU Name'],
            'Product_Line': row['Product Line EN (SKU Name) (Product)'],
            'Qty': int(row['Qty']) if pd.notnull(row['Qty']) else 1,
            'Price': float(row['Price']) if pd.notnull(row['Price']) else 0,
            'Reporting_Type': 'PC'
        })
        
    # 🎯 Bước B: Chuẩn hóa dữ liệu từ Sheet SO_NonPC và gộp chung vào mâm
    print("  ↳ Đang dọn dẹp dữ liệu Kênh Non-PC...")
    for _, row in df_npc.iterrows():
        list_clean.append({
            'Order_ID': str(row['ID']).strip(),
            'Sales_Day': pd.to_datetime(row['Sale Day']).date(),
            'Store_Code': str(row['Store Code']).strip(),
            'Salesman_MID': None, 
            'Product_ID': str(row['Product ID']).strip(),
            'SKU_Name': row['Product'],
            'Product_Line': row['Product Line EN (SKU Name) (Product)'],
            'Qty': int(row['QTY']) if pd.notnull(row['QTY']) else 1,
            'Price': float(row['Price']) if pd.notnull(row['Price']) else 0,
            'Reporting_Type': 'Non-PC'
        })

    df_all_new = pd.DataFrame(list_clean)
    
    # 🎯 Bước C: CƠ CHẾ KIỂM TRA UPDATE NEW DATA ONLY (Lọc trùng tuyệt đối)
    try:
        # Tải danh sách mã đơn hàng đang có sẵn trên NAS về để làm mốc đối chiếu
        existing_ids = pd.read_sql("SELECT Order_ID FROM T_SO_DATA", con=engine)['Order_ID'].tolist()
        existing_ids = [str(x).strip() for x in existing_ids]
    except:
        existing_ids = []
        
    # Chỉ giữ lại những dòng đơn hàng có ID chưa từng mọc trên con NAS nhà bro
    df_insert = df_all_new[~df_all_new['Order_ID'].isin(existing_ids)]
    
    if not df_insert.empty:
        df_insert.to_sql('T_SO_DATA', con=engine, if_exists='append', index=False)
        print(f"  ↳ ✓ THÀNH CÔNG RỰC RỠ! Đã nạp thêm {len(df_insert)} đơn hàng MỚI TINH lên NAS!")
    else:
        print("  ↳ 💡 Toàn bộ đơn hàng trong file đã tồn tại trên NAS. Hệ thống giữ nguyên mâm!")


# =====================================================================
# 🚀 KHU VỰC VẬN HÀNH CHÍNH (MAIN TRIGER)
# =====================================================================
if __name__ == "__main__":
    start_time = datetime.datetime.now()
    print("=====================================================================")
    print(f"🎬 BẮT ĐẦU KÍCH HOẠT ĐƯỜNG ỐNG DỮ LIỆU XIAOMI RETAIL - TIME: {start_time}")
    print("=====================================================================")
    
    # 🌟 CHỈ ĐỊNH THÁNG VẬN HÀNH DATA
    TARGET_MONTH = "2026-05" 
    
    # Đường dẫn tuyệt đối chuẩn đét tới 3 file Excel gốc (.xlsx) trên Mac của bro
    FILE_STAFF = "/Users/Henry/scripts/Retail_analytics/NAS PHP/Excel File/DataStaff_Export_PHP.xlsx"
    FILE_MAPPING = "/Users/Henry/scripts/Retail_analytics/NAS PHP/Excel File/Data_Retail_Mapping_Export_PHP.xlsx"
    FILE_SO_TOTAL = "/Users/Henry/scripts/Retail_analytics/NAS PHP/Excel File/DataSO_Export_PHP.xlsx"
    
    try:
        # 1. Thực thi bơm dữ liệu nhân sự gốc và lưu lịch sử biến động tháng
        upload_staff_and_history(FILE_STAFF, TARGET_MONTH)
        print("-" * 69)
        
        # 2. Thực thi bơm dữ liệu Retail Mapping lưu lịch sử tháng
        upload_retail_mapping(FILE_MAPPING, TARGET_MONTH)
        print("-" * 69)
        
        # 3. Thực thi gộp nguồn doanh số và lọc nạp đơn hàng mới tinh
        upload_so_data_new_only(FILE_SO_TOTAL)
        
        end_time = datetime.datetime.now()
        print("=====================================================================")
        print(f"🎉 TẤT CẢ ĐÃ HOÀN THÀNH HOÀN HẢO! TỔNG THỜI GIAN CHẠY: {end_time - start_time}")
        print("=====================================================================")
        
    except Exception as e:
        print("\n💥 LỖI HỆ THỐNG TRONG QUÁ TRÌNH VẬN HÀNH:")
        print(str(e))
        print("=====================================================================")