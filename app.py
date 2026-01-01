import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime
import plotly.express as px
import plotly.graph_objects as go

# Cấu hình trang
st.set_page_config(
    page_title="Phân tích thay đổi thông tin người nộp thuế",
    page_icon="📊",
    layout="wide"
)

# Tiêu đề
st.title("📊 Công cụ phân tích thay đổi thông tin người nộp thuế")
st.markdown("---")

# Sidebar để upload file
st.sidebar.header("📁 Tải lên dữ liệu")
uploaded_file = st.sidebar.file_uploader(
    "Chọn file Excel (.xlsx)",
    type=['xlsx'],
    help="Tải lên file Excel chứa dữ liệu lịch sử thay đổi thông tin"
)

# Hàm load và xử lý dữ liệu
@st.cache_data
def load_data(file):
    """Load và xử lý dữ liệu từ file Excel"""
    try:
        df = pd.read_excel(file, engine='openpyxl')
        return df
    except Exception as e:
        st.error(f"Lỗi khi đọc file: {str(e)}")
        return None

# Hàm chuẩn hóa tên cột
def normalize_column_name(col_name):
    """Chuẩn hóa tên cột để tìm kiếm dễ dàng hơn"""
    if pd.isna(col_name):
        return ""
    return str(col_name).lower().strip()

# Hàm tìm cột liên quan
def find_columns(df):
    """Tìm các cột quan trọng trong dataframe"""
    columns = {}
    col_names = [normalize_column_name(col) for col in df.columns]
    
    # Tìm cột tên trường kỹ thuật (ưu tiên "T.Trường")
    tech_field_keywords = ['t.trường', 't.truong', 't. trường', 't. truong', 
                          'tên trường', 'ten truong', 'field', 'trường kỹ thuật', 'truong ky thuat', 
                          'tên cột', 'ten cot', 'column', 'field name']
    for keyword in tech_field_keywords:
        for i, col in enumerate(col_names):
            if keyword in col:
                columns['tech_field'] = df.columns[i]
                break
        if 'tech_field' in columns:
            break
    
    # Tìm cột giá trị cũ (ưu tiên tìm chính xác "Giá trị cũ" với chữ G viết hoa)
    # Tìm chính xác tên cột trước
    for i, col in enumerate(df.columns):
        col_str = str(col).strip()
        if col_str == 'Giá trị cũ' or col_str.lower() == 'giá trị cũ':
            columns['old_value'] = col
            break
    
    # Nếu chưa tìm thấy, tìm theo từ khóa
    if 'old_value' not in columns:
        old_value_keywords = ['giá trị cũ', 'gia tri cu', 'old value', 'old', 'cũ', 'cu', 
                             'trước', 'truoc', 'before', 'giá trị trước']
        for keyword in old_value_keywords:
            for i, col in enumerate(col_names):
                if keyword in col:
                    columns['old_value'] = df.columns[i]
                    break
            if 'old_value' in columns:
                break
    
    # Tìm cột giá trị mới (ưu tiên tìm chính xác "Giá trị mới" với chữ G viết hoa)
    # Tìm chính xác tên cột trước
    for i, col in enumerate(df.columns):
        col_str = str(col).strip()
        if col_str == 'Giá trị mới' or col_str.lower() == 'giá trị mới':
            columns['new_value'] = col
            break
    
    # Nếu chưa tìm thấy, tìm theo từ khóa
    if 'new_value' not in columns:
        new_value_keywords = ['giá trị mới', 'gia tri moi', 'new value', 'new', 'mới', 'moi',
                             'sau', 'after', 'giá trị sau', 'gia tri sau']
        for keyword in new_value_keywords:
            for i, col in enumerate(col_names):
                if keyword in col:
                    columns['new_value'] = df.columns[i]
                    break
            if 'new_value' in columns:
                break
    
    # Tìm các cột thông tin khác (mã số thuế, tên, ngày thay đổi, etc.)
    tax_code_keywords = ['mã số thuế', 'ma so thue', 'mst', 'tax code', 'tax id']
    for keyword in tax_code_keywords:
        for i, col in enumerate(col_names):
            if keyword in col:
                columns['tax_code'] = df.columns[i]
                break
        if 'tax_code' in columns:
            break
    
    date_keywords = ['ngày', 'date', 'thời gian', 'thoi gian', 'time']
    for keyword in date_keywords:
        for i, col in enumerate(col_names):
            if keyword in col:
                columns['date'] = df.columns[i]
                break
        if 'date' in columns:
            break
    
    return columns

# Hàm chuẩn hóa giá trị để so sánh
def normalize_value(value):
    """Chuẩn hóa giá trị để so sánh có ý nghĩa"""
    if pd.isna(value) or value is None:
        return ""
    value_str = str(value).strip()
    # Loại bỏ khoảng trắng thừa và chuyển về chữ thường để so sánh
    value_str = ' '.join(value_str.split())
    return value_str.lower()

# Hàm xác định loại thay đổi
def classify_change_type(old_val, new_val):
    """Phân loại loại thay đổi"""
    old_norm = normalize_value(old_val)
    new_norm = normalize_value(new_val)
    
    # Không thay đổi
    if old_norm == new_norm:
        return "Không thay đổi"
    
    # Cả hai đều rỗng/null
    if not old_norm and not new_norm:
        return "Không thay đổi (cả hai đều rỗng)"
    
    # Từ rỗng sang có giá trị
    if not old_norm and new_norm:
        return "Thêm mới (từ rỗng)"
    
    # Từ có giá trị sang rỗng
    if old_norm and not new_norm:
        return "Xóa (về rỗng)"
    
    # Thay đổi có ý nghĩa (giá trị thực sự khác nhau)
    return "Thay đổi có ý nghĩa"

# Hàm phân tích thay đổi
def analyze_changes(df, tech_field_col, old_value_col, new_value_col):
    """Phân tích các thay đổi trong dữ liệu với phân loại có ý nghĩa"""
    if df is None or df.empty:
        return None
    
    # Tạo bản sao để xử lý
    analysis_df = df.copy()
    
    # Lưu giá trị gốc
    analysis_df[f'{old_value_col}_Gốc'] = analysis_df[old_value_col].copy()
    analysis_df[f'{new_value_col}_Gốc'] = analysis_df[new_value_col].copy()
    
    if old_value_col and new_value_col:
        # Phân loại thay đổi
        analysis_df['Loại thay đổi'] = analysis_df.apply(
            lambda row: classify_change_type(row[old_value_col], row[new_value_col]),
            axis=1
        )
        
        # Đánh dấu có thay đổi có ý nghĩa
        analysis_df['Có thay đổi có ý nghĩa'] = analysis_df['Loại thay đổi'].apply(
            lambda x: 'Có' if 'Thay đổi có ý nghĩa' in x or 'Thêm mới' in x or 'Xóa' in x else 'Không'
        )
        
        # Đánh dấu có thay đổi bất kỳ (bao gồm cả format)
        old_str = analysis_df[old_value_col].astype(str).str.strip()
        new_str = analysis_df[new_value_col].astype(str).str.strip()
        analysis_df['Có thay đổi bất kỳ'] = (old_str != new_str).replace({True: 'Có', False: 'Không'})
    
    return analysis_df

# Main app logic
if uploaded_file is not None:
    # Load dữ liệu
    df = load_data(uploaded_file)
    
    if df is not None:
        st.success(f"✅ Đã tải lên thành công! Dữ liệu có {len(df)} dòng và {len(df.columns)} cột.")
        
        # Tìm các cột quan trọng
        important_cols = find_columns(df)
        
        # Hiển thị thông tin cột
        with st.expander("🔍 Thông tin cột được phát hiện", expanded=True):
            col1, col2, col3, col4 = st.columns(4)
            
            with col1:
                if 'tech_field' in important_cols:
                    st.success(f"**Tên trường kỹ thuật:** {important_cols['tech_field']}")
                else:
                    st.warning("⚠️ Chưa tìm thấy cột tên trường kỹ thuật")
            
            with col2:
                if 'old_value' in important_cols:
                    st.success(f"**Giá trị cũ:** {important_cols['old_value']}")
                else:
                    st.warning("⚠️ Chưa tìm thấy cột giá trị cũ")
            
            with col3:
                if 'new_value' in important_cols:
                    st.success(f"**Giá trị mới:** {important_cols['new_value']}")
                else:
                    st.warning("⚠️ Chưa tìm thấy cột giá trị mới")
            
            with col4:
                if 'tax_code' in important_cols:
                    st.info(f"**Mã số thuế:** {important_cols['tax_code']}")
                if 'date' in important_cols:
                    st.info(f"**Ngày:** {important_cols['date']}")
        
        # Cho phép người dùng chọn cột thủ công nếu tự động không tìm thấy
        st.markdown("---")
        st.subheader("⚙️ Cấu hình cột phân tích")
        
        col1, col2, col3 = st.columns(3)
        
        with col1:
            tech_field_col = st.selectbox(
                "Chọn cột tên trường kỹ thuật:",
                options=[''] + list(df.columns),
                index=0 if 'tech_field' not in important_cols else list(df.columns).index(important_cols['tech_field']) + 1
            )
        
        with col2:
            old_value_col = st.selectbox(
                "Chọn cột giá trị cũ:",
                options=[''] + list(df.columns),
                index=0 if 'old_value' not in important_cols else list(df.columns).index(important_cols['old_value']) + 1
            )
        
        with col3:
            new_value_col = st.selectbox(
                "Chọn cột giá trị mới:",
                options=[''] + list(df.columns),
                index=0 if 'new_value' not in important_cols else list(df.columns).index(important_cols['new_value']) + 1
            )
        
        # Kiểm tra nếu đã chọn đủ cột
        if tech_field_col and old_value_col and new_value_col:
            # Phân tích dữ liệu
            analysis_df = analyze_changes(df, tech_field_col, old_value_col, new_value_col)
            
            st.markdown("---")
            st.subheader("📈 Kết quả phân tích")
            
            # Thống kê tổng quan
            col1, col2, col3, col4 = st.columns(4)
            
            total_changes = len(analysis_df)
            if 'Có thay đổi có ý nghĩa' in analysis_df.columns:
                meaningful_changes = len(analysis_df[analysis_df['Có thay đổi có ý nghĩa'] == 'Có'])
                no_meaningful_changes = len(analysis_df[analysis_df['Có thay đổi có ý nghĩa'] == 'Không'])
            else:
                meaningful_changes = 0
                no_meaningful_changes = total_changes
            
            if 'Loại thay đổi' in analysis_df.columns:
                change_types = analysis_df['Loại thay đổi'].value_counts()
            else:
                change_types = pd.Series()
            
            unique_fields = analysis_df[tech_field_col].nunique() if tech_field_col in analysis_df.columns else 0
            
            with col1:
                st.metric("Tổng số bản ghi", f"{total_changes:,}")
            with col2:
                st.metric("Thay đổi có ý nghĩa", f"{meaningful_changes:,}", 
                         delta=f"{meaningful_changes/total_changes*100:.1f}%" if total_changes > 0 else "0%")
            with col3:
                st.metric("Không thay đổi có ý nghĩa", f"{no_meaningful_changes:,}")
            with col4:
                st.metric("Số trường kỹ thuật", f"{unique_fields:,}")
            
            # Hiển thị phân bố loại thay đổi
            if len(change_types) > 0:
                st.markdown("#### 📊 Phân bố loại thay đổi")
                change_col1, change_col2, change_col3, change_col4 = st.columns(4)
                change_cols = [change_col1, change_col2, change_col3, change_col4]
                for idx, (change_type, count) in enumerate(change_types.head(4).items()):
                    if idx < len(change_cols):
                        with change_cols[idx]:
                            st.metric(change_type, f"{count:,}")
            
            # Bộ lọc
            st.markdown("---")
            st.subheader("🔽 Bộ lọc dữ liệu")
            
            filter_col1, filter_col2 = st.columns(2)
            
            with filter_col1:
                # Lọc theo trường kỹ thuật
                unique_tech_fields = ['Tất cả'] + sorted(analysis_df[tech_field_col].dropna().unique().tolist())
                selected_field = st.selectbox("Lọc theo trường kỹ thuật:", unique_tech_fields)
            
            with filter_col2:
                # Lọc theo loại thay đổi
                if 'Loại thay đổi' in analysis_df.columns:
                    unique_change_types = ['Tất cả'] + sorted(analysis_df['Loại thay đổi'].unique().tolist())
                    change_type_filter = st.selectbox("Lọc theo loại thay đổi:", unique_change_types)
                else:
                    change_type_filter = 'Tất cả'
            
            filter_col3, filter_col4 = st.columns(2)
            with filter_col3:
                # Lọc theo thay đổi có ý nghĩa
                if 'Có thay đổi có ý nghĩa' in analysis_df.columns:
                    meaningful_filter = st.selectbox("Lọc theo thay đổi có ý nghĩa:", 
                                                    ['Tất cả', 'Có thay đổi có ý nghĩa', 'Không có thay đổi có ý nghĩa'])
                else:
                    meaningful_filter = 'Tất cả'
            
            with filter_col4:
                # Tìm kiếm trong giá trị
                search_term = st.text_input("🔍 Tìm kiếm trong giá trị cũ/mới:", "")
            
            # Áp dụng bộ lọc
            filtered_df = analysis_df.copy()
            if selected_field != 'Tất cả':
                filtered_df = filtered_df[filtered_df[tech_field_col] == selected_field]
            if change_type_filter != 'Tất cả' and 'Loại thay đổi' in filtered_df.columns:
                filtered_df = filtered_df[filtered_df['Loại thay đổi'] == change_type_filter]
            if meaningful_filter == 'Có thay đổi có ý nghĩa' and 'Có thay đổi có ý nghĩa' in filtered_df.columns:
                filtered_df = filtered_df[filtered_df['Có thay đổi có ý nghĩa'] == 'Có']
            elif meaningful_filter == 'Không có thay đổi có ý nghĩa' and 'Có thay đổi có ý nghĩa' in filtered_df.columns:
                filtered_df = filtered_df[filtered_df['Có thay đổi có ý nghĩa'] == 'Không']
            if search_term:
                search_lower = search_term.lower()
                mask = (
                    filtered_df[old_value_col].astype(str).str.lower().str.contains(search_lower, na=False) |
                    filtered_df[new_value_col].astype(str).str.lower().str.contains(search_lower, na=False)
                )
                filtered_df = filtered_df[mask]
            
            # Hiển thị bảng dữ liệu
            st.markdown("---")
            st.subheader("📋 Dữ liệu chi tiết")
            st.info(f"Hiển thị {len(filtered_df)} dòng dữ liệu")
            
            # Chọn cột hiển thị
            display_cols = [tech_field_col, old_value_col, new_value_col]
            if 'tax_code' in important_cols:
                display_cols.insert(0, important_cols['tax_code'])
            if 'date' in important_cols:
                display_cols.append(important_cols['date'])
            if 'Loại thay đổi' in filtered_df.columns:
                display_cols.append('Loại thay đổi')
            if 'Có thay đổi có ý nghĩa' in filtered_df.columns:
                display_cols.append('Có thay đổi có ý nghĩa')
            
            # Lọc chỉ các cột có trong dataframe
            display_cols = [col for col in display_cols if col in filtered_df.columns]
            
            st.dataframe(
                filtered_df[display_cols],
                use_container_width=True,
                height=400
            )
            
            # Tải xuống dữ liệu đã lọc
            csv = filtered_df[display_cols].to_csv(index=False, encoding='utf-8-sig')
            st.download_button(
                label="📥 Tải xuống dữ liệu đã lọc (CSV)",
                data=csv,
                file_name=f"phan_tich_thay_doi_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                mime="text/csv"
            )
            
            # Biểu đồ phân tích
            st.markdown("---")
            st.subheader("📊 Biểu đồ phân tích")
            
            chart_col1, chart_col2 = st.columns(2)
            
            with chart_col1:
                # Biểu đồ số lượng thay đổi theo trường kỹ thuật
                if len(filtered_df) > 0:
                    field_counts = filtered_df[tech_field_col].value_counts().head(10)
                    fig1 = px.bar(
                        x=field_counts.values,
                        y=field_counts.index,
                        orientation='h',
                        title="Top 10 trường kỹ thuật có nhiều thay đổi nhất",
                        labels={'x': 'Số lượng thay đổi', 'y': 'Tên trường kỹ thuật'}
                    )
                    fig1.update_layout(height=400)
                    st.plotly_chart(fig1, use_container_width=True)
            
            with chart_col2:
                # Biểu đồ loại thay đổi
                if 'Loại thay đổi' in filtered_df.columns:
                    change_type_counts = filtered_df['Loại thay đổi'].value_counts()
                    fig2 = px.pie(
                        values=change_type_counts.values,
                        names=change_type_counts.index,
                        title="Phân bố loại thay đổi"
                    )
                    fig2.update_layout(height=400)
                    st.plotly_chart(fig2, use_container_width=True)
                elif 'Có thay đổi có ý nghĩa' in filtered_df.columns:
                    meaningful_counts = filtered_df['Có thay đổi có ý nghĩa'].value_counts()
                    fig2 = px.pie(
                        values=meaningful_counts.values,
                        names=meaningful_counts.index,
                        title="Phân bố thay đổi có ý nghĩa"
                    )
                    fig2.update_layout(height=400)
                    st.plotly_chart(fig2, use_container_width=True)
            
            # Bảng thống kê theo trường kỹ thuật
            st.markdown("---")
            st.subheader("📊 Thống kê theo trường kỹ thuật")
            
            if len(filtered_df) > 0:
                stats_df = filtered_df.groupby(tech_field_col).agg({
                    old_value_col: 'count',
                }).rename(columns={old_value_col: 'Tổng số bản ghi'})
                
                # Thống kê theo loại thay đổi
                if 'Loại thay đổi' in filtered_df.columns:
                    change_type_stats = filtered_df.groupby([tech_field_col, 'Loại thay đổi']).size().unstack(fill_value=0)
                    stats_df = pd.concat([stats_df, change_type_stats], axis=1)
                
                # Thống kê thay đổi có ý nghĩa
                if 'Có thay đổi có ý nghĩa' in filtered_df.columns:
                    meaningful_stats = filtered_df.groupby([tech_field_col, 'Có thay đổi có ý nghĩa']).size().unstack(fill_value=0)
                    if 'Có' in meaningful_stats.columns:
                        stats_df['Có thay đổi có ý nghĩa'] = meaningful_stats['Có']
                    if 'Không' in meaningful_stats.columns:
                        stats_df['Không thay đổi có ý nghĩa'] = meaningful_stats['Không']
                
                stats_df = stats_df.sort_values('Tổng số bản ghi', ascending=False)
                st.dataframe(stats_df, use_container_width=True)
        
        else:
            st.warning("⚠️ Vui lòng chọn đầy đủ 3 cột: Tên trường kỹ thuật, Giá trị cũ, và Giá trị mới để bắt đầu phân tích.")
        
        # Hiển thị dữ liệu gốc
        with st.expander("👀 Xem dữ liệu gốc"):
            st.dataframe(df, use_container_width=True)
    
else:
    st.info("👆 Vui lòng tải lên file Excel từ sidebar để bắt đầu phân tích.")
    st.markdown("""
    ### Hướng dẫn sử dụng:
    1. **Tải lên file Excel** chứa dữ liệu lịch sử thay đổi thông tin người nộp thuế
    2. Ứng dụng sẽ tự động tìm các cột:
       - **Tên trường kỹ thuật** (tên cột chứa thông tin về trường dữ liệu)
       - **Giá trị cũ** (giá trị trước khi thay đổi)
       - **Giá trị mới** (giá trị sau khi thay đổi)
    3. Nếu không tự động phát hiện, bạn có thể chọn thủ công từ dropdown
    4. Sử dụng các bộ lọc để xem chi tiết các thay đổi
    5. Tải xuống kết quả phân tích dưới dạng CSV
    
    ### Cấu trúc dữ liệu mong đợi:
    File Excel nên chứa các cột:
    - **Cột tên trường kỹ thuật** (ví dụ: "T.Trường", "Tên trường kỹ thuật", "Field Name")
    - **Cột giá trị cũ** (ví dụ: "Giá trị cũ", "Old Value")
    - **Cột giá trị mới** (ví dụ: "Giá trị mới", "New Value")
    - (Tùy chọn) Mã số thuế, Ngày thay đổi, và các thông tin khác
    
    ### Tính năng phân tích thay đổi có ý nghĩa:
    - Tự động phân loại các loại thay đổi: Thay đổi có ý nghĩa, Thêm mới, Xóa, Không thay đổi
    - Phân biệt thay đổi có ý nghĩa với thay đổi chỉ về format/khoảng trắng
    - Lọc và tìm kiếm theo loại thay đổi
    - Thống kê chi tiết theo từng trường kỹ thuật
    """)

