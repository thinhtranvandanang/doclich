# 06. LỖI VÀ VẤN ĐỀ

## 1. Lỗi đã phát hiện và ĐÃ KHẮC PHỤC
1. **Lỗi TypeScript kiểu căn dọc trong `ExcelJS` (`src/utils/scheduleEngine.ts`)**:
   - *Mô tả*: Khi chạy `tsc --noEmit`, thuộc tính `alignment.vertical = 'center'` gây lỗi biên dịch `TS2322` do `ExcelJS` định nghĩa giá trị căn giữa theo chiều dọc là `'middle'` (khác với `'center'` trong `openpyxl`).
   - *Khắc phục*: Đã sửa thành `vertical: 'middle'` ở cả 3 vị trí trong `src/utils/scheduleEngine.ts`. `tsc --noEmit` đã pass.

## 2. Lỗi CHƯA KHẮC PHỤC
- Chưa phát hiện lỗi runtime hoặc lỗi cú pháp nào còn tồn đọng trong source code hiện tại.

## 3. Các giới hạn kỹ thuật & Rủi ro tiềm ẩn cần lưu ý
1. **Container AI Studio không cài `openpyxl` / `pandas` và không chạy được Tkinter GUI**:
   - Kiểm tra trực tiếp trong container cho thấy `Python 3.11.2` có sẵn nhưng chưa cài `openpyxl` (`ModuleNotFoundError: No module named 'openpyxl'`) và chưa cài `pandas` (`ModuleNotFoundError: No module named 'pandas'`), đồng thời môi trường server Linux headless không có màn hình hiển thị giao diện Tkinter. Do đó `python_app/schedule_splitter.py` và `python_app/convert_to_template.py` mới chỉ được kiểm tra cú pháp (`py_compile`), **chưa chạy end-to-end bằng Python**.
2. **Giả định về cấu trúc file `Schedule.xlsx` nguồn**:
   - *Ô gộp (`Merged Cells`)*: Trong một số file Excel thực tế, nhãn `"Tuần 1-3"`, `"Tuần 1"`, `"Thứ hai"` hoặc mã môn kéo dài nhiều tiết có thể bị merge cells. Trong `openpyxl` / `ExcelJS`, các ô phụ trong vùng merge sẽ mang giá trị `None`/`null`. Logic hiện tại chưa tự động "giải merge" (unmerge & fill down/right) cho các tiết học bị merge dọc, có thể làm sót tiết thứ 2 nếu một môn 2 tiết được gộp chung 1 ô.
   - *Quy tắc nhận diện mã môn học*: Hàm `normalize_and_validate_subject` / `normalizeAndValidateSubject` yêu cầu mã môn dài $\le 20$ ký tự, không dấu tiếng Việt, không chứa `/`, và **bắt buộc chứa ít nhất 1 chữ số** (`^[A-Z]{2,8}[-_]?[A-Z0-9]*\d[A-Z0-9]*$`). Nếu file thực tế có mã môn chỉ gồm chữ cái (ví dụ `"MATH"`, `"ENGLISH"`) hoặc có tên môn kèm dấu tiếng Việt trong cùng ô, bộ lọc sẽ coi đó là ghi chú và bỏ qua.
   - *Biến thể tiêu đề ô A1*: Regex tìm `HỌC KỲ ... (...)`, `Lớp: ...`, `Phòng học: ...`. Nếu file nguồn dùng nhãn khác (ví dụ `"Semester:"`, `"Class:"`, `"Room:"` hoàn toàn bằng tiếng Anh hoặc định dạng ngày `YYYY-MM-DD`), hàm `parse_header_metadata` sẽ báo lỗi.
   - *Học kỳ nghỉ xen kẽ / Lệch ngày giữa các khối*: Logic cộng dồn `current_date += timedelta(days=1)` giả định các khối tuần nối tiếp nhau liên tục không nhảy cóc tuần trống.
3. **Code dư trong `src/App.tsx` và `package.json`**:
   - Sau khi ẩn menu `Mã nguồn Python` và `Cơ chế quét động`, khối JSX render `activeTab === 'python'` và `activeTab === 'architecture'` vẫn nằm trong `src/App.tsx` (kèm import raw các file `.py` vào bundle Vite).
   - Các gói `@google/genai`, `express`, `motion` có trong `package.json` từ template ban đầu nhưng không dùng tới.

## 4. Những vấn đề cần xác minh
- Cần chạy kiểm thử thực tế với ít nhất 1 file `Schedule.xlsx` thật của người dùng để xác minh:
  1. Cấu trúc dòng tiêu đề A1 thực tế.
  2. Có sử dụng `Merged Cells` cho các tiết học hoặc khối tuần hay không.
  3. Toàn bộ danh sách mã môn học thực tế có khớp Regex hiện tại hay không.
- Cần xác minh giao diện Tkinter (`schedule_splitter.py`) và bộ chuyển đổi 7 cột (`convert_to_template.py`) trên máy người dùng sau khi chạy `pip install -r python_app/requirements.txt` (kiểm tra hiển thị cột `Ngày` `2026-12-28 00:00:00` trong Excel).
