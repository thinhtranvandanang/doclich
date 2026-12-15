# 05. TRẠNG THÁI HIỆN TẠI

- **Thời điểm cập nhật**: 14/12/2026
- **Nhiệm vụ gần nhất**: Viết mã Python (`pandas + openpyxl`) chuyển đổi/xuất file `.xlsx` theo mẫu 7 cột tiếng Việt (`python_app/convert_to_template.py`).

## 1. Những chức năng đã hoàn thành (HOÀN THÀNH)
- **Python Desktop Engine & Tkinter GUI (`python_app/schedule_splitter.py`)**:
  - Đã viết hoàn chỉnh logic Regex tiêu đề, quét khối tuần động, nhận diện ca sáng/chiều, lọc ghi chú, gán giảng viên trên `Treeview`, sắp xếp theo thời gian, đánh số `Session No.` và xuất file `<Class>_<Subject>.xlsx` bằng `openpyxl`.
  - Đã kiểm tra cú pháp Python (`python3 -m py_compile`) không lỗi.
- **Script tạo file mẫu Python (`python_app/generate_sample_schedule.py`)**:
  - Sinh file mẫu 17 tuần và 21 tuần; đã kiểm tra cú pháp Python.
- **Script chuyển đổi sang mẫu 7 cột tiếng Việt (`python_app/convert_to_template.py`)**:
  - Đã viết hoàn chỉnh bằng `pandas + openpyxl` (hỗ trợ 1 file hoặc cả thư mục qua hàm Python hoặc CLI).
  - Đã kiểm tra cú pháp Python (`python3 -m py_compile`) không lỗi; chạy thực tế chưa xác minh do container thiếu `pandas`/`openpyxl`.
- **Web App xử lý & xem trước Excel (`src/App.tsx`, `src/utils/scheduleEngine.ts`)**:
  - Nạp file `.xlsx` (kéo thả hoặc chọn file), nạp mẫu 17 tuần / 21 tuần, tải xuống file mẫu `.xlsx`.
  - Hiển thị thông tin bóc tách tự động và danh sách ghi chú đã lọc.
  - Nhập tên Giảng viên cho từng môn, xem trước bảng 8 cột kèm ô lọc tìm kiếm.
  - Xuất từng file `<Class>_<Subject>.xlsx` hoặc xuất trọn gói `.zip`.
  - Ẩn menu `Mã nguồn Python` và `Cơ chế quét động` khỏi thanh điều hướng.
  - Đã kiểm tra `vite build` và `tsc --noEmit` đều thành công.
- **Hệ thống bộ nhớ dự án (`AI_PROJECT_MEMORY/`)**:
  - Đã thiết lập và cập nhật đầy đủ 10 file tài liệu bằng tiếng Việt.

## 2. Những chức năng đang thực hiện (ĐANG THỰC HIỆN)
- Không có tính năng code nào đang viết dở.

## 3. Những chức năng chưa thực hiện / chưa xác minh
- **Kiểm thử thực thi `python_app/convert_to_template.py` với `pandas + openpyxl`** (Trạng thái: `CHƯA XÁC MINH` / `BỊ CHẶN` trong container AI Studio vì chưa cài `pandas` và `openpyxl`).
- **Kiểm thử trên file `Schedule.xlsx` thật của người dùng** (Trạng thái: `CHƯA XÁC MINH` — chưa có file thật từ người dùng).
- **Chạy thực tế cửa sổ Tkinter GUI và xuất file qua `openpyxl`** (Trạng thái: `CHƯA XÁC MINH` / `BỊ CHẶN` trong container Linux headless).
- **Xác nhận có tích hợp mẫu xuất 7 cột tiếng Việt vào `schedule_splitter.py` và Web App hay không** (Trạng thái: `CHƯA THỰC HIỆN` — chờ người dùng xác nhận).

## 4. Tình trạng hệ thống
- **Web Build (`npm run build`)**: Thành công.
- **TypeScript Lint (`npm run lint`)**: Thành công (`tsc --noEmit` exit code 0).
- **Python Syntax (`py_compile`)**: Hợp lệ trên Python 3.11.2 cho cả 3 script trong `python_app/`.
