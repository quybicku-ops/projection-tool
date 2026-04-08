import streamlit as st
import pandas as pd
import numpy as np
import calendar
import datetime
import sqlite3
import io
import matplotlib.pyplot as plt
from sklearn.linear_model import LinearRegression
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# ==========================================
# 1. CÁC HÀM XỬ LÝ LOGIC & DATA CHÍNH
# ==========================================

def init_db():
    """Khởi tạo database SQLite để lưu log."""
    conn = sqlite3.connect('projection_logs.db')
    c = conn.cursor()
    c.execute('''
        CREATE TABLE IF NOT EXISTS logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            timestamp DATETIME DEFAULT CURRENT_TIMESTAMP,
            platform TEXT,
            mkt_cost REAL,
            cpd REAL,
            arpu_type TEXT,
            rr1_type TEXT,
            projected_new_device REAL,
            projected_n1 REAL,
            projected_a1 REAL,
            projected_revenue REAL,
            projected_profit REAL
        )
    ''')
    conn.commit()
    conn.close()

def log_to_db(platform, mkt_cost, cpd, arpu_type, rr1_type, proj_nd, proj_n1, proj_a1, proj_rev, proj_profit):
    """Lưu trữ thông tin dự phóng vào database."""
    conn = sqlite3.connect('projection_logs.db')
    c = conn.cursor()
    c.execute('''
        INSERT INTO logs (platform, mkt_cost, cpd, arpu_type, rr1_type, projected_new_device, projected_n1, projected_a1, projected_revenue, projected_profit)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (platform, mkt_cost, cpd, arpu_type, rr1_type, proj_nd, proj_n1, proj_a1, proj_rev, proj_profit))
    conn.commit()
    conn.close()

def parse_current_month_data(df, platform):
    """Đọc dữ liệu tháng hiện tại từ file template forprojection."""
    # Xác định index cột dựa trên platform
    name_col_idx = 1 if platform == "IOS" else 6
    val_col_idx = 2 if platform == "IOS" else 7
    
    current_data = {}
    current_date = None
    
    # Duyệt file để lấy ngày tháng và các chỉ số
    for idx, row in df.iterrows():
        # Tìm ngày tháng chuẩn dạng YYYY-MM-DD
        val_str = str(row.iloc[val_col_idx]).strip()
        try:
            parsed_date = pd.to_datetime(val_str, format='%Y-%m-%d', errors='raise')
            if current_date is None:
                current_date = parsed_date
        except:
            pass
        
        # Lấy tên metric và giá trị
        metric_name = str(row.iloc[name_col_idx]).strip()
        metric_val = row.iloc[val_col_idx]
        
        if pd.notna(metric_name) and metric_name != 'nan' and metric_name != 'None':
            try:
                # Ép kiểu float cho an toàn
                current_data[metric_name] = float(metric_val)
            except:
                pass
                
    return current_data, current_date

def train_linear_regression(df_x, df_y, col_x, col_y):
    """Huấn luyện mô hình Linear Regression 1 biến."""
    # Ghép dữ liệu theo Date để đảm bảo khớp dữ liệu
    merged = pd.merge(df_x[['Date', col_x]], df_y[['Date', col_y]], on='Date').dropna()
    X = merged[col_x].values.reshape(-1, 1)
    Y = merged[col_y].values
    
    model = LinearRegression()
    model.fit(X, Y)
    
    return model, X, Y, merged

def create_regression_plot(X, Y, model, x_label, y_label):
    """Tạo biểu đồ phân tán (Scatter plot) và đường hồi quy để xuất slide."""
    fig, ax = plt.subplots(figsize=(5, 3))
    ax.scatter(X, Y, color='blue', alpha=0.5, label='Actual Data')
    ax.plot(X, model.predict(X), color='red', linewidth=2, label='Regression Line')
    ax.set_xlabel(x_label)
    ax.set_ylabel(y_label)
    ax.legend()
    plt.tight_layout()
    
    # Lưu hình ảnh vào bộ nhớ tạm (BytesIO)
    img_stream = io.BytesIO()
    plt.savefig(img_stream, format='png')
    img_stream.seek(0)
    plt.close(fig)
    return img_stream

# ==========================================
# 2. XỬ LÝ GIAO DIỆN STREAMLIT CHÍNH
# ==========================================
def main():
    st.set_page_config(page_title="Projection Tool", layout="wide")
    st.title("📊 Game Business & Metrics Projection Tool")
    
    init_db()

    # --- KHU VỰC 1: CHỌN PLATFORM ---
    st.header("1. Cấu hình Cơ bản")
    platform = st.radio("Chọn Platform để phân tích:", ("IOS", "ANDROID"), horizontal=True)

    # --- KHU VỰC 2: UPLOAD FILES ---
    st.header("2. Upload Data Files")
    col1, col2, col3, col4 = st.columns(4)
    file_proj = col1.file_uploader("Template PnL (forprojection)", type=["csv", "xlsx"])
    file_nd = col2.file_uploader("New Device History", type=["csv"])
    file_n1 = col3.file_uploader("N1 History", type=["csv"])
    file_a1 = col4.file_uploader("A1 History", type=["csv"])

    # --- KHU VỰC 3: INPUT SỐ LIỆU DỰ KIẾN ---
    st.header("3. Nhập Tham Số Dự Phóng")
    c1, c2, c3, c4 = st.columns(4)
    
    # MKT Cost
    mkt_cost_val = c1.number_input("MKT-UA Cost dự kiến", min_value=0.0, value=100000000.0, step=1000000.0)
    mkt_cost_unit = c1.selectbox("Đơn vị MKT Cost", ("VNĐ", "USD"))
    
    # CPD
    cpd_val = c2.number_input("CPD dự kiến", min_value=0.01, value=15000.0, step=1000.0)
    cpd_unit = c2.selectbox("Đơn vị CPD", ("VNĐ", "USD"))
    
    # Tỷ giá
    EXCHANGE_RATE = 25800
    
    # Chuẩn hoá tiền tệ về VNĐ
    mkt_cost_vnd = mkt_cost_val * EXCHANGE_RATE if mkt_cost_unit == "USD" else mkt_cost_val
    cpd_vnd = cpd_val * EXCHANGE_RATE if cpd_unit == "USD" else cpd_val

    # ARPU & RR1
    arpu_choice = c3.selectbox("Cấu hình ARPU", ("Đi ngang (Giữ nguyên hiện tại)", "Thay đổi"))
    arpu_new = None
    if arpu_choice == "Thay đổi":
        arpu_new = c3.number_input("Nhập ARPU mới (VNĐ)", min_value=0.0, value=5000.0)

    rr1_choice = c4.selectbox("Cấu hình RR1", ("Đi ngang (Giữ nguyên hiện tại)", "Thay đổi"))
    rr1_new = None
    if rr1_choice == "Thay đổi":
        rr1_new = c4.number_input("Nhập RR1 mới (0.0 - 1.0)", min_value=0.0, max_value=1.0, value=0.3)

    # --- CHẠY TÍNH TOÁN ---
    if st.button("🚀 Chạy Mô Hình Dự Phóng", type="primary"):
        if not all([file_proj, file_nd, file_n1, file_a1]):
            st.error("Vui lòng upload đầy đủ 4 files dữ liệu để tiến hành tính toán!")
            return

        with st.spinner("Đang tính toán mô hình..."):
            try:
                # 1. Đọc dữ liệu hiện tại
                df_proj = pd.read_csv(file_proj) if file_proj.name.endswith('.csv') else pd.read_excel(file_proj)
                curr_data, curr_date = parse_current_month_data(df_proj, platform)
                
                if not curr_date:
                    st.error("Không tìm thấy ngày chuẩn (VD: 2026-03-01) trong template forprojection.")
                    return
                
                # Tính toán thời gian
                curr_month_days = calendar.monthrange(curr_date.year, curr_date.month)[1]
                
                # Tháng projection (Tháng tiếp theo)
                next_month = curr_date.month % 12 + 1
                next_year = curr_date.year + (1 if curr_date.month == 12 else 0)
                proj_month_days = calendar.monthrange(next_year, next_month)[1]

                # Các chỉ số cơ sở
                curr_rev_gross = curr_data.get('Portal Revenue Gross', 0)
                curr_a1_avg = curr_data.get('A1Avg', 1)
                
                rev_daily = curr_rev_gross / curr_month_days
                arpu_daily_avg = rev_daily / curr_a1_avg if curr_a1_avg else 0
                
                # 2. Xử lý file lịch sử
                df_nd = pd.read_csv(file_nd)
                df_n1 = pd.read_csv(file_n1)
                df_a1 = pd.read_csv(file_a1)

                # Rename cột đầu thành Date nếu cần
                for d in [df_nd, df_n1, df_a1]:
                    d.rename(columns={d.columns[0]: 'Date'}, inplace=True)

                # Cột cần trích xuất theo Platform
                nd_col = "NewDevice_iOS" if platform == "IOS" else "NewDevice_Android"
                n1_col = "ios_ZPPortal_cotyphu" if platform == "IOS" else "and_ZPPortal_cotyphu"
                a1_col = "ios_ZPPortal_cotyphu" if platform == "IOS" else "and_ZPPortal_cotyphu"

                # 3. Chạy Regression
                # Mô hình 1: New Device -> N1
                model_n1, X_nd, Y_n1, _ = train_linear_regression(df_nd, df_n1, nd_col, n1_col)
                # Mô hình 2: N1 -> A1
                model_a1, X_n1, Y_a1, _ = train_linear_regression(df_n1, df_a1, n1_col, a1_col)

                # Dự phóng các step
                proj_new_device_total = mkt_cost_vnd / cpd_vnd
                proj_new_device_daily = proj_new_device_total / proj_month_days

                proj_n1_daily = model_n1.predict([[proj_new_device_daily]])[0]
                proj_a1_daily = model_a1.predict([[proj_n1_daily]])[0]

                # 4. Tính toán PnL & Game Metrics Projection
                proj_metrics = {}
                proj_metrics['A1Avg'] = proj_a1_daily
                
                # ARPU áp dụng
                applied_arpu = arpu_new if arpu_choice == "Thay đổi" else arpu_daily_avg
                proj_metrics['Portal Revenue Gross'] = proj_a1_daily * applied_arpu * proj_month_days
                
                # Portal Payment Cost dựa trên % thay đổi Revenue Gross
                rev_change_pct = (proj_metrics['Portal Revenue Gross'] - curr_rev_gross) / curr_rev_gross if curr_rev_gross != 0 else 0
                proj_metrics['Portal Payment Cost'] = curr_data.get('Portal Payment Cost', 0) * (1 + rev_change_pct)
                
                proj_metrics['MKT - UA Cost'] = mkt_cost_vnd
                proj_metrics['Portal Profit'] = proj_metrics['Portal Revenue Gross'] - proj_metrics['Portal Payment Cost'] - proj_metrics['MKT - UA Cost']
                
                net_rev = proj_metrics['Portal Revenue Gross'] - proj_metrics['Portal Payment Cost']
                proj_metrics['%Mkt Cost / Net Portal Rev'] = proj_metrics['MKT - UA Cost'] / net_rev if net_rev != 0 else 0
                
                cost_sum = proj_metrics['MKT - UA Cost'] + proj_metrics['Portal Payment Cost']
                proj_metrics['ROI'] = proj_metrics['Portal Profit'] / cost_sum if cost_sum != 0 else 0
                
                # A30 & N1Avg
                proj_metrics['N1Avg'] = proj_n1_daily
                base_a30_ratio = curr_data.get('A30', 0) / curr_a1_avg if curr_a1_avg != 0 else 0
                proj_metrics['A30'] = proj_metrics['A1Avg'] * base_a30_ratio
                
                # RR1
                proj_metrics['RR1'] = rr1_new if rr1_choice == "Thay đổi" else curr_data.get('RR1', 0)

                # 5. Cấu trúc Dataframe Output
                output_data = []
                metrics_list = [
                    'Portal Revenue Gross', 'Portal Payment Cost', 'MKT - UA Cost', 
                    'Portal Profit', '%Mkt Cost / Net Portal Rev', 'ROI',
                    'A1Avg', 'N1Avg', 'A30', 'RR1'
                ]
                
                for m in metrics_list:
                    curr_val = curr_data.get(m, 0)
                    proj_val = proj_metrics.get(m, 0)
                    pct_change = (proj_val - curr_val) / curr_val if curr_val != 0 else 0
                    output_data.append({
                        "Metric": m,
                        "Current Month": curr_val,
                        "Projection Month": proj_val,
                        "% Change": pct_change
                    })
                
                df_out = pd.DataFrame(output_data)

                # Lưu Database Logs
                log_to_db(platform, mkt_cost_vnd, cpd_vnd, arpu_choice, rr1_choice, 
                          proj_new_device_total, proj_n1_daily, proj_a1_daily, 
                          proj_metrics['Portal Revenue Gross'], proj_metrics['Portal Profit'])

                st.success("TÍNH TOÁN HOÀN TẤT!")
                
                # ==========================================
                # HIỂN THỊ DỮ LIỆU CÓ TÔ MÀU
                # ==========================================
                st.subheader(f"Bảng Kết Quả Dự Phóng: {platform}")

                def highlight_change(row):
                    """Tô màu logic theo chỉ số Tăng (Good/Bad) và Giảm."""
                    val = row['% Change']
                    metric = row['Metric']
                    good_increase = ['Portal Revenue Gross', 'Portal Profit', 'ROI', 'A1Avg', 'N1Avg', 'A30', 'RR1']
                    
                    if pd.isna(val) or val == 0:
                        return [''] * len(row)
                        
                    color = ''
                    if val > 0:
                        color = '#d4edda' if metric in good_increase else '#f8d7da' # Xanh lợt / Đỏ lợt
                    else:
                        color = '#f8d7da' if metric in good_increase else '#d4edda'
                        
                    return [''] * 3 + [f'background-color: {color}']

                # Format hiển thị
                format_dict = {
                    'Current Month': '{:,.2f}',
                    'Projection Month': '{:,.2f}',
                    '% Change': '{:.2%}'
                }
                
                st.dataframe(df_out.style.apply(highlight_change, axis=1).format(format_dict), use_container_width=True)

                # ==========================================
                # XUẤT FILE POWERPOINT (PPTX)
                # ==========================================
                st.subheader("Trích xuất Báo cáo")
                
                # 1. Vẽ hai biểu đồ cần thiết lưu vào bộ nhớ
                plot1_stream = create_regression_plot(X_nd, Y_n1, model_n1, 'New Device Daily', 'N1 Daily')
                plot2_stream = create_regression_plot(X_n1, Y_a1, model_a1, 'N1 Daily', 'A1 Daily')

                # 2. Tạo Slide
                prs = Presentation()
                slide = prs.slides.add_slide(prs.slide_layouts[5]) # Title slide layout
                
                # Thêm tiêu đề
                title_shape = slide.shapes.title
                title_shape.text = f"Projection Report - Platform: {platform}"
                
                # Vẽ Table Báo Cáo
                rows = len(df_out) + 1
                cols = 4
                top = Inches(1.5)
                left = Inches(0.5)
                width = Inches(5.0)
                height = Inches(0.8)
                table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
                table = table_shape.table
                
                # Headers
                headers = ['Metric', 'Current', 'Projection', '% Change']
                for i, hd in enumerate(headers):
                    table.cell(0, i).text = hd
                
                # Fill data
                for i, row in df_out.iterrows():
                    table.cell(i+1, 0).text = str(row['Metric'])
                    table.cell(i+1, 1).text = f"{row['Current Month']:,.0f}"
                    table.cell(i+1, 2).text = f"{row['Projection Month']:,.0f}"
                    table.cell(i+1, 3).text = f"{row['% Change']:.1%}"
                    
                # Chèn biểu đồ Regression
                slide.shapes.add_picture(plot1_stream, Inches(5.8), Inches(1.5), width=Inches(3.8))
                slide.shapes.add_picture(plot2_stream, Inches(5.8), Inches(4.5), width=Inches(3.8))

                # Lưu output ra BytesIO
                pptx_io = io.BytesIO()
                prs.save(pptx_io)
                pptx_io.seek(0)

                st.download_button(
                    label="📥 Export to Presentation (PPTX)",
                    data=pptx_io,
                    file_name=f"Projection_{platform}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )

            except Exception as e:
                st.error(f"Đã xảy ra lỗi trong quá trình tính toán: {str(e)}")

if __name__ == "__main__":
    main()