import streamlit as st
import pandas as pd
import google.generativeai as genai

# ==========================================
# 1. CẤU HÌNH HỆ THỐNG
# ==========================================
# Henry dán API Key lấy từ https://aistudio.google.com/ vào đây nhen
GEMINI_API_KEY = "DÁN_API_KEY_CỦA_HENRY_TẠI_ĐÂY" 

if GEMINI_API_KEY != "DÁN_API_KEY_CỦA_HENRY_TẠI_ĐÂY":
    genai.configure(api_key=GEMINI_API_KEY)
    model = genai.GenerativeModel('gemini-1.5-flash') # Model nhanh và rẻ
else:
    model = None

# Đường dẫn file của Henry
FILE_PATH = "/Users/Henry/Library/CloudStorage/OneDrive-Personal/Onedrive Xiaomi/On progress/Data InM/ASM Tracking/PC Manage Test.xlsx"

# Cấu hình giao diện Streamlit
st.set_page_config(page_title="Xiaomi PC Analyzer", page_icon="🚀", layout="wide")

# ==========================================
# 2. HÀM XỬ LÝ DỮ LIỆU
# ==========================================
@st.cache_data
def load_data():
    try:
        # Đọc sheet PC_Manage
        df = pd.read_excel(FILE_PATH, sheet_name="PC_Manage")
        # Làm sạch: Bỏ dòng trống và chuẩn hóa tên cột
        df = df.dropna(subset=['Promoter Name 1'])
        return df
    except Exception as e:
        st.error(f"Lỗi đọc file: {e}")
        return None

# ==========================================
# 3. GIAO DIỆN CHÍNH
# ==========================================
st.title("📊 Xiaomi PC Performance Analyzer v1.0")
st.markdown(f"**Dữ liệu từ:** `{FILE_PATH.split('/')[-1]}`")

df = load_data()

if df is not None:
    # --- Sidebar: Bộ lọc ---
    st.sidebar.header("🔍 Tìm kiếm nhân sự")
    search_query = st.sidebar.text_input("Nhập tên PC cần tìm:", "")
    
    # Lọc danh sách dựa trên ô tìm kiếm
    filtered_names = df[df['Promoter Name 1'].str.contains(search_query, case=False)]['Promoter Name 1'].unique()
    
    selected_pc = st.sidebar.selectbox("Chọn nhân sự từ danh sách:", filtered_names)

    if selected_pc:
        # Lấy dữ liệu chi tiết của nhân viên được chọn
        user_data = df[df['Promoter Name 1'] == selected_pc].iloc[0]
        
        # --- Tầng 1: Thông tin nhân sự ---
        with st.container():
            c1, c2, c3, c4 = st.columns(4)
            c1.markdown(f"### 👤 {user_data['Promoter Name 1']}")
            c2.write(f"**Mã NV:** {user_data['Employee ID']}")
            c3.write(f"**Giám sát:** {user_data['Supervisor']}")
            c4.write(f"**Khu vực:** {user_data['Region']}")
        
        st.divider()

        # --- Tầng 2: Chỉ số KPI (Màu sắc trực quan) ---
        m1, m2, m3, m4 = st.columns(4)
        
        perf_rrp = user_data['RRP %'] * 100
        perf_qty = user_data['Qty %'] * 100
        
        m1.metric("Doanh số (RRP)", f"{user_data['Actual RRP']:,.0f}đ")
        m2.metric("Target RRP", f"{user_data['Target RRP']:,.0f}đ")
        
        # Hiển thị delta xanh nếu đạt > 100%, đỏ nếu dưới
        m3.metric("% Hoàn thành (RRP)", f"{perf_rrp:.1f}%", 
                  delta=f"{perf_rrp-100:.1f}%", 
                  delta_color="normal" if perf_rrp >= 100 else "inverse")
        
        m4.metric("Số máy (Qty)", f"{user_data['Actual Qty']} / {user_data['Target Qty']}",
                  delta=f"{perf_qty-100:.1f}%")

        st.divider()

        # --- Tầng 3: Phân tích AI (Giống trong clip) ---
        st.subheader("🤖 Trợ lý phân tích Gemini")
        
        if st.button("✨ Phân tích chuyên sâu cho nhân sự này"):
            if model:
                with st.spinner(f"Đang phân tích hiệu suất của {selected_pc}..."):
                    # Tạo Prompt gửi cho AI
                    prompt = f"""
                    Bạn là một chuyên gia phân tích dữ liệu của Xiaomi Vietnam. 
                    Dựa trên dữ liệu tháng này của nhân viên {selected_pc}:
                    - Doanh số thực đạt: {user_data['Actual RRP']:,.0f}đ (Đạt {perf_rrp:.1f}% Target)
                    - Số máy bán ra: {user_data['Actual Qty']} máy (Đạt {perf_qty:.1f}% Target)
                    - Giám sát trực tiếp: {user_data['Supervisor']}
                    
                    Hãy viết một đoạn phân tích ngắn gọn (khoảng 150-200 chữ) bằng tiếng Việt bao gồm:
                    1. Đánh giá nhanh tình hình (tốt hay chưa tốt).
                    2. Dự báo khả năng hoàn thành tháng.
                    3. Đưa ra 2 lời khuyên hành động thực tế (về phân khúc giá hoặc dòng máy) để cải thiện kết quả.
                    Dùng văn phong chuyên nghiệp nhưng khích lệ.
                    """
                    
                    response = model.generate_content(prompt)
                    st.success("Kết quả phân tích:")
                    st.write(response.text)
            else:
                st.warning("Henry chưa dán API Key kìa! Dán vào dòng số 8 trong code để dùng AI nhen.")

# Footer
st.sidebar.markdown("---")
st.sidebar.info("App được xây dựng bởi Henry @ Nha Trang")