# 07. CÔNG VIỆC TIẾP THEO

| Thứ tự | Công việc | Mức độ ưu tiên | Phụ thuộc | Điều kiện hoàn thành |
| :---: | :--- | :---: | :--- | :--- |
| 1 | Kiểm thử `convert_to_template.py` trên máy có cài `pandas + openpyxl` và xác nhận người dùng có muốn tích hợp mẫu 7 cột tiếng Việt trực tiếp vào `schedule_splitter.py` & Web App hay không | **Cao** | Người dùng chạy thử hoặc phản hồi xác nhận | File xuất ra có sheet `Sheet1`, 7 cột tiếng Việt đúng chuẩn, cột A kiểu `datetime` hiển thị `YYYY-MM-DD 00:00:00` |
| 2 | Kiểm thử `schedule_splitter.py` và bản Web bằng file `Schedule.xlsx` thực tế từ người dùng | **Cao** | Người dùng cung cấp file `Schedule.xlsx` thực tế | Đọc thành công 100% tuần, không sót môn học, ngày học khớp lịch thực tế |
| 3 | Xử lý trường hợp `Merged Cells` (nếu file thật có gộp ô giữa các tiết học hoặc giữa các ngày) | **Cao** (nếu phát sinh ở bước 2) | Kết quả kiểm tra bước 2 | Các tiết gộp được nhân bản giá trị đầy đủ cho từng tiết / từng ngày mà không bị bỏ sót |
| 4 | Chạy và kiểm tra trực tiếp GUI Tkinter (`python_app/schedule_splitter.py`) trên máy đích có cài Python + `openpyxl` | **Trung bình** | Môi trường Desktop có Tkinter & `pip install -r python_app/requirements.txt` | Cửa sổ GUI mở bình thường, nhập giảng viên mượt, xuất file không phát sinh exception |
| 5 | Xác nhận với người dùng việc xóa hẳn hay giữ lại code tab `python` & `architecture` đang bị ẩn menu trong `src/App.tsx` | **Thấp** | Ý kiến xác nhận từ người dùng | Nếu đồng ý xóa: gỡ JSX/imports không dùng trong `src/App.tsx` để giảm dung lượng bundle; build & lint pass |
| 6 | Bổ sung unit test tự động cho bộ parser & converter (cả Python `unittest`/`pytest` và TypeScript) nếu dự án mở rộng thêm định dạng lịch | **Thấp** | Ổn định cấu trúc file nguồn | Có bộ test chạy pass các ca: 15/17/21 tuần, ca sáng/chiều, lọc ngày nghỉ, convert 7 cột |
