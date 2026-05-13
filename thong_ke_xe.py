import streamlit as st
import pandas as pd
import os
import glob
import tkinter as tk
from tkinter import filedialog
from datetime import datetime
import time
import plotly.express as px  
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

# --- KIỂM TRA THƯ VIỆN BỔ SUNG ---
try:
    from streamlit_autorefresh import st_autorefresh
except ImportError:
    st.error("❌ Anh Vinken hãy cài thư viện hỗ trợ bằng lệnh: pip install streamlit-autorefresh watchdog plotly openpyxl")
    st.stop()

# Cấu hình giao diện Pro
st.set_page_config(page_title="Vinken AX Pro Analytics", layout="wide")

# --- QUẢN LÝ CẤU HÌNH ---
CONFIG_FILE = "vinken_config.txt"

def save_path(path):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        f.write(path)

def load_path():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return f.read().strip()
        except:
            return ""
    return ""

# --- CƠ CHẾ WATCHDOG ---
class UpdateHandler(FileSystemEventHandler):
    def on_any_event(self, event):
        if event.src_path.endswith((".xlsx", ".xls", ".csv")):
            st.cache_data.clear()

def start_watchdog(path):
    if "observer" not in st.session_state:
        try:
            event_handler = UpdateHandler()
            st.session_state.observer = Observer()
            st.session_state.observer.schedule(event_handler, path, recursive=False)
            st.session_state.observer.start()
        except:
            pass

# --- HÀM VẼ BIỂU ĐỒ (SỬA LỖI TRỤC X CHO VINKEN) ---
def draw_bar_labels(df, x_col, y_col, title, color_hex="#1E88E5"):
    if df.empty: return
    df_plot = df.copy()
    # Ép kiểu cột X sang string để tránh Plotly hiểu lầm là trục số (Sửa lỗi theo hình 2)
    df_plot[x_col] = df_plot[x_col].astype(str)
    df_sorted = df_plot.sort_values(by=y_col, ascending=False)
    
    fig = px.bar(df_sorted, x=x_col, y=y_col, title=title, text=y_col)
    fig.update_traces(textposition='outside', marker_color=color_hex, cliponaxis=False)
    max_val = df_sorted[y_col].max()
    fig.update_layout(
        xaxis_title=None, 
        yaxis_title="Số lượng", 
        height=450,
        xaxis={'type': 'category'}, # Cố định trục X là dạng nhãn
        yaxis=dict(range=[0, max_val * 1.2]), 
        margin=dict(t=50, b=50, l=25, r=25)
    )
    st.plotly_chart(fig, use_container_width=True)

# --- HÀM TẠO BẢNG CÓ STT ---
def display_with_stt(df, columns_rename):
    if df.empty: return
    df_out = df.copy()
    df_out.insert(0, 'STT', range(1, len(df_out) + 1))
    st.dataframe(
        df_out.rename(columns=columns_rename), 
        use_container_width=True, 
        hide_index=True,
        column_config={"STT": st.column_config.NumberColumn(format="%d")}
    )

st.markdown("<h1 style='text-align: center; color: #1E88E5;'>🚀 HỆ THỐNG PHÂN TÍCH AX REAL-TIME - VINKEN PRO</h1>", unsafe_allow_html=True)

now = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
st.markdown(f"<p style='text-align: center; color: #28a745; font-weight: bold;'>🕒 Dữ liệu cập nhật lúc: {now}</p>", unsafe_allow_html=True)

st_autorefresh(interval=5000, key="vinken_heartbeat")

if "folder_path" not in st.session_state:
    st.session_state.folder_path = load_path()

st.sidebar.markdown("### 🛠️ THIẾT LẬP NGUỒN")
if st.sidebar.button("📁 CHỌN THƯ MỤC DATA"):
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    path = filedialog.askdirectory(master=root)
    root.destroy()
    if path:
        st.session_state.folder_path = path
        save_path(path)
        st.cache_data.clear()
        st.rerun()

current_path = st.session_state.folder_path

if current_path and os.path.exists(current_path):
    start_watchdog(current_path)
    st.sidebar.success("🟢 Chế độ Real-time đang bật")
    st.sidebar.info(f"📂 Nguồn: {os.path.basename(current_path)}")
    if st.sidebar.button("🔄 Thay đổi nguồn"):
        if "observer" in st.session_state:
            st.session_state.observer.stop()
            del st.session_state.observer
        st.session_state.folder_path = ""
        if os.path.exists(CONFIG_FILE): os.remove(CONFIG_FILE)
        st.rerun()
else:
    st.sidebar.warning("⚠️ Anh Vinken hãy chọn thư mục chứa dữ liệu.")

# --- LOGIC GỘP DỮ LIỆU ---
def find_and_read_all(folder, keywords):
    all_dfs = []
    files = []
    for ext in ["*.xlsx", "*.xls", "*.csv"]:
        files.extend(glob.glob(os.path.join(folder, ext)))
    
    for f in files:
        fname = os.path.basename(f).upper()
        if fname.startswith("~$"): continue
        if any(k in fname for k in keywords):
            try:
                df = pd.read_csv(f) if f.endswith('.csv') else pd.read_excel(f)
                if not df.empty:
                    if 'Financial date' in df.columns:
                        df['Financial date'] = pd.to_datetime(df['Financial date'], errors='coerce', dayfirst=True)
                    all_dfs.append(df)
            except: continue
    
    if all_dfs:
        combined = pd.concat(all_dfs, ignore_index=True)
        if 'Financial date' in combined.columns:
            combined = combined.sort_values('Financial date', ascending=True)
        return combined
    return None

def find_and_read_single(folder, keywords):
    for ext in ["*.xlsx", "*.xls", "*.csv"]:
        files = glob.glob(os.path.join(folder, ext))
        for f in files:
            fname = os.path.basename(f).upper()
            if any(k in fname for k in keywords) and not fname.startswith("~$"):
                try:
                    return pd.read_csv(f) if f.endswith('.csv') else pd.read_excel(f)
                except: continue
    return None

@st.cache_data(show_spinner="Đang nạp dữ liệu mới...")
def process_ax_data(folder):
    df_sales = find_and_read_all(folder, ["CHI TIẾT", "CHITIET"])
    df_dm = find_and_read_single(folder, ["DANH MỤC", "DANHMUC"])
    df_kho = find_and_read_single(folder, ["MÃ KHO", "MAKHO", "CỬA HÀNG", "CUAHANG"])

    if df_sales is None or df_dm is None or df_kho is None:
        return None, "Thiếu file dữ liệu nguồn."

    try:
        df_sales.columns = df_sales.columns.str.strip()
        df_dm.columns = df_dm.columns.str.strip()
        df_kho.columns = df_kho.columns.str.strip()

        df_sales = df_sales.dropna(subset=['Engine Number']).copy()
        df_sales = df_sales.drop_duplicates(subset=['Engine Number'], keep='last')
        df_sales = df_sales.dropna(subset=['Financial date'])

        dm_cols = ['Item number', 'Product name', 'Manufacturer', 'Item group']
        if 'ĐỜI XE' in df_dm.columns: dm_cols.append('ĐỜI XE')
        
        dm_sub = df_dm[dm_cols].drop_duplicates('Item number')
        df_final = pd.merge(df_sales, dm_sub, on='Item number', how='left')
        
        if 'ĐỜI XE' in df_final.columns:
            df_final['Đời xe hiển thị'] = df_final['ĐỜI XE'].fillna(df_final['Product name'])
        else:
            df_final['Đời xe hiển thị'] = df_final['Product name']
        
        col_ma_ch = 'MÃ CH' if 'MÃ CH' in df_kho.columns else 'MÃ KHO'
        col_ten_ch = 'CỬA HÀNG' if 'CỬA HÀNG' in df_kho.columns else df_kho.columns[-1]
        
        df_kho[col_ma_ch] = df_kho[col_ma_ch].astype(str).str.strip()
        kho_map = dict(zip(df_kho[col_ma_ch], df_kho[col_ten_ch]))
        
        df_final['Warehouse'] = df_final['Warehouse'].astype(str).str.strip()
        df_final['Tên Cửa Hàng'] = df_final['Warehouse'].map(kho_map).fillna(df_final['Warehouse'])
        df_final['Tên Cửa Hàng'] = df_final['Tên Cửa Hàng'].astype(str)

        return df_final, None
    except Exception as e:
        return None, f"Lỗi xử lý dữ liệu: {str(e)}"

# --- HIỂN THỊ GIAO DIỆN ---
if current_path and os.path.exists(current_path):
    data, err = process_ax_data(current_path)
    
    if err:
        st.error(f"❌ {err}")
    elif data is not None:
        st.sidebar.markdown("### 🔍 BỘ LỌC NÂNG CAO")
        all_warehouses = sorted([str(x) for x in data['Tên Cửa Hàng'].unique()])
        sel_warehouses = st.sidebar.multiselect("🏢 Chọn Cửa hàng", all_warehouses, default=all_warehouses)
        
        min_date = data['Financial date'].min().to_pydatetime()
        max_date = data['Financial date'].max().to_pydatetime()
        # Định dạng ngày DD/MM/YYYY cho Vinken
        date_range = st.sidebar.date_input("📅 Chọn khoảng ngày", [min_date, max_date], format="DD/MM/YYYY")
        
        all_refs = sorted(data['Reference'].unique().astype(str))
        sel_refs = st.sidebar.multiselect("🧾 Reference", all_refs, default=[r for r in all_refs if "Sales order" in r])
        all_groups = sorted([str(g) for g in data['Item group'].unique() if pd.notna(g)])
        sel_groups = st.sidebar.multiselect("📦 Item Group", all_groups, default=all_groups)

        if len(date_range) == 2:
            start_date, end_date = pd.to_datetime(date_range[0]), pd.to_datetime(date_range[1])
            mask = (data['Financial date'] >= start_date) & \
                    (data['Financial date'] <= end_date) & \
                    (data['Tên Cửa Hàng'].isin(sel_warehouses)) & \
                    (data['Reference'].astype(str).isin(sel_refs)) & \
                    (data['Item group'].astype(str).isin(sel_groups))
            df_view = data[mask]
            
            st.subheader(f"📊 Báo cáo từ {start_date.strftime('%d/%m/%Y')} đến {end_date.strftime('%d/%m/%Y')}")
            
            tab1, tab_daily, tab_brand_monthly, tab2, tab3, tab4, tab5 = st.tabs([
                "🏢 TỔNG CỬA HÀNG", "📅 SL BÁN XE HẰNG NGÀY", "📈 TỔNG SL BÁN THEO HÃNG", 
                "🏍️ THEO HÃNG", "📊 CHI TIẾT CỬA HÀNG", "🔥 ĐỜI XE BÁN CHẠY", "⚠️ XE CHƯA CÓ ĐỜI XE"
            ])
            
            with tab1:
                # Groupby và ép kiểu Tên Cửa Hàng sang string để hiển thị nhãn chuẩn
                res_k = df_view.groupby('Tên Cửa Hàng')['Engine Number'].count().reset_index(name='SL').sort_values('SL', ascending=False)
                res_k['Tên Cửa Hàng'] = res_k['Tên Cửa Hàng'].astype(str)
                draw_bar_labels(res_k, 'Tên Cửa Hàng', 'SL', "Số lượng xe theo Cửa hàng (Giảm dần)")
                display_with_stt(res_k, {'Tên Cửa Hàng': 'Cửa hàng', 'SL': 'Số lượng xe'})

            with tab_daily:
                if not df_view.empty:
                    daily_data = df_view.copy()
                    daily_data['Ngày_DT'] = pd.to_datetime(daily_data['Financial date'])
                    daily_data['Ngày'] = daily_data['Ngày_DT'].dt.strftime('%d/%m/%Y')
                    daily_res = daily_data.groupby(['Ngày', 'Ngày_DT'])['Engine Number'].count().reset_index(name='SL').sort_values('Ngày_DT')
                    fig_daily = px.line(daily_res, x='Ngày', y='SL', title="Tổng số lượng xe bán ra hằng ngày", markers=True, text='SL')
                    fig_daily.update_traces(textposition="top center")
                    st.plotly_chart(fig_daily, use_container_width=True)
                    
                    st.markdown("#### Chi tiết số lượng hằng ngày")
                    daily_pivot = daily_data.pivot_table(index='Ngày_DT', columns='Tên Cửa Hàng', values='Engine Number', aggfunc='count', fill_value=0)
                    daily_pivot.insert(0, 'TỔNG', daily_pivot.sum(axis=1))
                    daily_pivot = daily_pivot.sort_index(ascending=False)
                    daily_pivot.index = daily_pivot.index.strftime('%d/%m/%Y')
                    st.dataframe(daily_pivot, use_container_width=True)

            with tab_brand_monthly:
                if not df_view.empty:
                    df_m = df_view.copy()
                    df_m['Tháng'] = df_m['Financial date'].dt.strftime('T%m.%Y')
                    brand_pivot = df_m.pivot_table(index='Tháng', columns='Manufacturer', values='Engine Number', aggfunc='count', fill_value=0)
                    brand_pivot['TỔNG'] = brand_pivot.sum(axis=1)
                    totals = brand_pivot.sum().to_frame().T
                    totals.index = ['TỔNG CỘNG']
                    brand_final = pd.concat([brand_pivot.iloc[::-1], totals])
                    st.dataframe(brand_final.style.format("{:,}").set_properties(**{'background-color': '#f0f2f6', 'font-weight': 'bold'}, subset=pd.IndexSlice[['TỔNG CỘNG'], :]), use_container_width=True)

            with tab2:
                res_h = df_view.groupby('Manufacturer')['Engine Number'].count().reset_index(name='SL').sort_values('SL', ascending=False)
                draw_bar_labels(res_h, 'Manufacturer', 'SL', "Số lượng xe theo Hãng", "#FF4B4B")
                display_with_stt(res_h, {'Manufacturer': 'Hãng xe', 'SL': 'Số lượng'})

            with tab3:
                target_kho = st.selectbox("Chọn Cửa hàng xem chi tiết:", all_warehouses)
                df_kho_detail = df_view[df_view['Tên Cửa Hàng'] == target_kho]
                st.info(f"Cửa hàng: **{target_kho}** | Tổng xe: **{len(df_kho_detail)}**")
                bike_dist = df_kho_detail.groupby('Đời xe hiển thị')['Engine Number'].count().reset_index(name='SL').sort_values('SL', ascending=False)
                draw_bar_labels(bike_dist, 'Đời xe hiển thị', 'SL', f"Chi tiết tại {target_kho}", "#28a745")

            with tab4:
                res_model = df_view.groupby(['Đời xe hiển thị', 'Manufacturer'])['Engine Number'].count().reset_index(name='SL').sort_values('SL', ascending=False)
                draw_bar_labels(res_model, 'Đời xe hiển thị', 'SL', "Đời xe bán chạy")
                display_with_stt(res_model, {'Đời xe hiển thị': 'Đời xe', 'SL': 'Số lượng'})

            with tab5:
                if 'ĐỜI XE' in df_view.columns:
                    missing = df_view[df_view['ĐỜI XE'].isna() | (df_view['ĐỜI XE'].astype(str).str.strip() == "")]
                    df_miss = missing[['Item number', 'Product name']].drop_duplicates()
                    if not df_miss.empty:
                        st.warning(f"Phát hiện {len(df_miss)} mã sản phẩm chưa khai báo ĐỜI XE.")
                        display_with_stt(df_miss, {})
                    else:
                        st.success("Tất cả sản phẩm đã được khai báo đầy đủ! 🎉")

            with st.expander("📄 DANH SÁCH ENGINE NUMBER (HỖ TRỢ TÌM KIẾM)"):
                df_raw = df_view[['Financial date', 'Engine Number', 'Đời xe hiển thị', 'Manufacturer', 'Tên Cửa Hàng', 'Reference']].copy()
                df_raw['Financial date'] = df_raw['Financial date'].dt.strftime('%d/%m/%Y')
                st.dataframe(df_raw, use_container_width=True, hide_index=True)
else:
    st.info("👋 Chào anh Vinken! Hãy chọn thư mục DATA AX.")
