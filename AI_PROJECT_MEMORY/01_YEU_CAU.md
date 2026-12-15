# 01. YÊU CẦU HỆ THỐNG

## 1. Yêu cầu chức năng

| Mã YC | Nội dung yêu cầu | Thành phần thực hiện | Trạng thái xác minh |
| :--- | :--- | :--- | :--- |
| FR-01 | Đọc file `Schedule.xlsx` và bóc tách tự động bằng Regex các trường: `Term`, `Date_Begin`, `Date_End`, `Class`, `Room` từ vùng tiêu đề (ô A1 / các dòng đầu trước khối tuần) | `python_app/schedule_splitter.py` & `src/utils/scheduleEngine.ts` | HOÀN THÀNH (đã kiểm chứng trên dữ liệu mẫu sinh từ code) / CHƯA XÁC MINH trên file thật của người dùng |
| FR-02 | Quét động toàn bộ các khối tuần liên tiếp từ trên xuống dưới sheet (không giới hạn 5 khối / 15 tuần; hỗ trợ 17, 21 tuần hoặc bất kỳ) | `scan_schedule_workbook` (Python) & `parseScheduleBuffer` (TS) | HOÀN THÀNH |
| FR-03 | Nhận diện Ca học dựa theo nhãn cột A (`Tiết 1–5`: Ca Sáng; `Tiết 6–10`: Ca Chiều) | `scan_schedule_workbook` (Python) & `parseScheduleBuffer` (TS) | HOÀN THÀNH |
| FR-04 | Tính toán ngày thực tế tăng liên tục theo từng cột ngày từ `Date_Begin` (`+1 ngày` cho mỗi cột từ Thứ Hai đến CN) | `current_date += timedelta(days=1)` / `addDays(currentDate, 1)` | HOÀN THÀNH |
| FR-05 | Trích xuất mã môn học hợp lệ (chuẩn hóa in hoa, bỏ khoảng trắng thừa) và loại bỏ ô trống, ghi chú sự kiện / ngày nghỉ (như `"Nghỉ lễ 2/9"`, `"Khai giảng K22"`) | `normalize_and_validate_subject` (Python) & `normalizeAndValidateSubject` (TS) | HOÀN THÀNH |
| FR-06 | Tự động gom danh sách môn học duy nhất và cho phép người dùng nhập/gán tên Giảng viên (`Lecturer`) cho từng môn | Tkinter GUI (`Treeview` + ô nhập) & Web UI (`App.tsx`) | HOÀN THÀNH |
| FR-07 | Sắp xếp buổi học theo trình tự thời gian tăng dần và đánh số `Session No.` (`1, 2, 3...`) cho từng môn | `export_subject_schedules` (Python) & `getSubjectSessions` (TS) | HOÀN THÀNH |
| FR-08 | Xuất file `<Class>_<Subject>.xlsx` gồm 8 cột chuẩn (`Term`, `Date`, `Slot`, `Room`, `Lecturer`, `Subject`, `Session No.`, `Class`), căn giữa, có viền, tiêu đề in đậm nền nhẹ, auto-width | `export_subject_schedules` (Python) & `exportSubjectWorkbookBuffer` (TS) | HOÀN THÀNH |
| FR-09 | Giao diện Web hỗ trợ xem trước lịch theo môn, lọc tìm kiếm, tải file mẫu 17/21 tuần, xuất từng file `.xlsx` hoặc xuất tất cả dạng `.zip` | `src/App.tsx` | HOÀN THÀNH |
| FR-10 | Ẩn menu `Mã nguồn Python` và nút truy cập nhanh tương ứng trên giao diện Web | `src/App.tsx` | HOÀN THÀNH |
| FR-11 | Ẩn menu `Cơ chế quét động` trên thanh điều hướng Web | `src/App.tsx` | HOÀN THÀNH |
| FR-12 | Script Python (`pandas + openpyxl`) chuyển đổi file nguồn sang mẫu chuẩn 7 cột tiếng Việt (`Sheet1`: `Ngày`, `Ca học`, `Tên phòng`, `Giảng viên`, `Mã môn`, `Buổi học`, `Tên lớp`), cột `Ngày` kiểu `datetime` (`yyyy-mm-dd hh:mm:ss`), bỏ `Term`, giữ nguyên `Session No.` | `python_app/convert_to_template.py` | CHƯA XÁC MINH thực thi (đã pass `py_compile`, container chưa cài `pandas`/`openpyxl`) |

## 2. Yêu cầu phi chức năng
- **Clean Code & Xử lý ngoại lệ**: Code Python có `try/except`, kiểm tra đầu vào, thông báo lỗi qua `messagebox`, chú thích tiếng Việt rõ ràng. Code Web xử lý trạng thái loading, empty, error rõ ràng.
- **Hiệu năng & Xử lý cục bộ**: Toàn bộ việc đọc/ghi Excel trên Web chạy hoàn toàn tại trình duyệt bằng `ExcelJS` và `JSZip`, không cần upload file nhạy cảm lên máy chủ ngoài.
- **Tính chính xác kiểu dữ liệu & trình bày**: Số liệu trên Web dùng `tabular-nums`, bảng Excel xuất ra cố định dòng tiêu đề (`freeze_panes` / `views`) và căn chỉnh độ rộng cột tự động. Riêng bộ chuyển đổi mẫu 7 cột (`convert_to_template.py`) bảo đảm cột `Ngày` ghi đúng kiểu `datetime` thật trong Excel với format `yyyy-mm-dd hh:mm:ss`, `Ca học` & `Buổi học` kiểu `int`, các cột còn lại kiểu text.
- **Độc lập ngữ cảnh dài hạn**: Duy trì thư mục `AI_PROJECT_MEMORY/` bằng tiếng Việt song song với mã nguồn.

## 3. Các yêu cầu người dùng đã xác nhận
1. Xây dựng chương trình Python hoàn chỉnh dùng `openpyxl`, `re`, `datetime`, `tkinter` đáp ứng toàn bộ logic quét động, phân công giảng viên và xuất file `<Class>_<Subject>.xlsx` 8 cột.
2. **Ẩn menu `Mã nguồn Python`** khỏi giao diện Web (yêu cầu ở lượt thứ 2, đã thực hiện).
3. **Ẩn menu `Cơ chế quét động`** khỏi thanh điều hướng Web (yêu cầu ở lượt thứ 3, đã thực hiện).
4. **Thiết lập thư mục `AI_PROJECT_MEMORY/`** gồm 10 file tài liệu tiếng Việt và quy trình tự động cập nhật bộ nhớ dự án.
5. **Cung cấp mã Python (`pandas + openpyxl`) tạo/chuyển đổi file `.xlsx` theo đúng cấu trúc mẫu 7 cột tiếng Việt** (`Sheet1`, cột `Ngày` kiểu `datetime` format `yyyy-mm-dd hh:mm:ss`, bỏ `Term`, giữ nguyên `Session No.`).

## 4. Các yêu cầu chưa xác nhận / Cần kiểm tra thêm
- **Tích hợp chuẩn đầu ra 7 cột tiếng Việt vào `schedule_splitter.py` và Web App hay giữ riêng script `convert_to_template.py`**: Chưa xác nhận người dùng có muốn thay thế định dạng xuất 8 cột tiếng Anh hiện tại trong `python_app/schedule_splitter.py` và `src/utils/scheduleEngine.ts` bằng mẫu 7 cột tiếng Việt mới hay không.
- **File `Schedule.xlsx` thực tế của người dùng**: Chưa có file mẫu thật do người dùng cung cấp để kiểm tra các biến thể thực tế (ví dụ: ô gộp `merged cells` ở dòng `Tuần 1`, tiêu đề có nhiều biến thể xuống dòng hoặc định dạng ngày khác `DD/MM/YYYY`, mã môn có cấu trúc đặc biệt không chứa chữ số...).
- **Việc giữ hay xóa hẳn tab nội dung `python` và `architecture` trong `src/App.tsx`**: Hiện tại người dùng chỉ yêu cầu *ẩn menu* (`Mã nguồn Python` và `Cơ chế quét động`), do đó phần JSX render `activeTab === 'python'` và `activeTab === 'architecture'` vẫn còn nằm trong `src/App.tsx` nhưng không có nút menu điều hướng tới. Chưa xác nhận có cần xóa hẳn khỏi mã nguồn hay giữ nguyên để có thể bật lại sau.
- **Trạng thái chạy thực tế của Tkinter GUI và script `pandas + openpyxl` trên máy người dùng (Windows/macOS/Linux Desktop)**: Chưa xác minh do môi trường AI Studio là Linux container không có màn hình GUI và chưa cài `openpyxl`, `pandas`.
