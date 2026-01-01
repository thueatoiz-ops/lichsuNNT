# Công cụ phân tích thay đổi thông tin người nộp thuế

Ứng dụng Streamlit để phân tích và theo dõi các thay đổi trong thông tin người nộp thuế thông qua việc so sánh giá trị cũ và giá trị mới của các trường kỹ thuật.

## Tính năng

- 📊 **Phân tích tự động**: Tự động phát hiện các cột quan trọng (tên trường kỹ thuật, giá trị cũ, giá trị mới)
- 🔍 **Bộ lọc mạnh mẽ**: Lọc dữ liệu theo trường kỹ thuật và trạng thái thay đổi
- 📈 **Trực quan hóa**: Biểu đồ và thống kê chi tiết về các thay đổi
- 📥 **Xuất dữ liệu**: Tải xuống kết quả phân tích dưới dạng CSV
- 🎯 **Giao diện thân thiện**: Dễ sử dụng, không cần kiến thức lập trình

## Cài đặt

1. Cài đặt các thư viện cần thiết:
```bash
pip install -r requirements.txt
```

## Chạy ứng dụng

```bash
streamlit run app.py
```

Ứng dụng sẽ mở tự động trong trình duyệt tại `http://localhost:8501`

## Sử dụng

1. **Tải lên file Excel**: Chọn file Excel chứa dữ liệu lịch sử thay đổi từ sidebar
2. **Kiểm tra cột**: Xem các cột đã được phát hiện tự động
3. **Cấu hình cột**: Nếu cần, chọn lại các cột từ dropdown
4. **Xem kết quả**: 
   - Xem thống kê tổng quan
   - Sử dụng bộ lọc để tìm kiếm cụ thể
   - Xem biểu đồ phân tích
   - Xem bảng thống kê chi tiết
5. **Tải xuống**: Tải kết quả đã lọc về máy

## Cấu trúc dữ liệu

File Excel nên chứa các cột sau:

- **Tên trường kỹ thuật**: Tên của trường dữ liệu đã thay đổi
- **Giá trị cũ**: Giá trị trước khi thay đổi
- **Giá trị mới**: Giá trị sau khi thay đổi
- (Tùy chọn) **Mã số thuế**: Mã số thuế của người nộp thuế
- (Tùy chọn) **Ngày thay đổi**: Thời gian thay đổi

## Yêu cầu hệ thống

- Python 3.8+
- Streamlit 1.28+
- Pandas 2.0+
- Plotly 5.17+
- Openpyxl 3.1+

