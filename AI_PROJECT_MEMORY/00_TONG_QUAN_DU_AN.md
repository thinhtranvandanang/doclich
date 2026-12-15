# 00. TỔNG QUAN DỰ ÁN

## 1. Tên dự án
- **Tên hiển thị trong hệ thống (`metadata.json`)**: `Schedule Splitter Studio`
- **Tên mô-đun Python Desktop (`python_app/schedule_splitter.py`)**: Công Cụ Bóc Tách Thời Khóa Biểu Theo Môn Học (`Dynamic Schedule Splitter`)
- **Tên gói `package.json`**: `react-example` (tên mặc định từ template khởi tạo ban đầu)

## 2. Mục tiêu
Xây dựng giải pháp tự động hóa hoàn toàn việc đọc file thời khóa biểu tổng quát dạng Excel (`Schedule.xlsx`) và bóc tách thành các file lịch học riêng lẻ cho từng môn học theo định dạng `<TênLớp>_<MãMôn>.xlsx`, nhằm thay thế macro VBA cũ vốn bộc lộ nhiều nhược điểm:
- Macro VBA cũ hardcode cố định 5 khối tuần (15 tuần), dẫn đến bỏ sót hoàn toàn dữ liệu khi thời khóa biểu thực tế kéo dài 17 tuần, 21 tuần hoặc nhiều hơn.
- Macro VBA cũ yêu cầu người dùng nhập tay nhiều thông tin dễ nhầm lẫn.

Giải pháp hiện tại trong dự án gồm 2 thành phần song song:
1. **Ứng dụng Python Desktop GUI (`python_app/schedule_splitter.py`)**: Chạy độc lập trên máy người dùng bằng Tkinter + OpenPyXL.
2. **Ứng dụng Web tương tác (`src/`)**: Giao diện React + Vite + ExcelJS + JSZip chạy trực tiếp trên trình duyệt (trong môi trường Google AI Studio Build) cho phép thao tác, xem trước, nạp file mẫu 17/21 tuần và tải từng file `.xlsx` hoặc gói `.zip`.

## 3. Đối tượng sử dụng
- Cán bộ đào tạo, giáo vụ, điều phối lịch học hoặc giảng viên cần tách thời khóa biểu tổng hợp của một lớp thành lịch giảng dạy chi tiết cho từng môn học.
- Người dùng nội bộ chạy trực tiếp trên trình duyệt hoặc chạy app Python Desktop cục bộ.

## 4. Phạm vi chức năng
- Bóc tách tự động thông tin tiêu đề file `Schedule.xlsx` bằng Regex: `Term`, `Date_Begin`, `Date_End`, `Class`, `Room`.
- Quét khối lịch động (`Dynamic Block Scanning`) từ trên xuống dưới hết sheet, hỗ trợ mọi số lượng tuần (15, 17, 21 tuần hoặc bất kỳ).
- Tự động nhận diện ca học dựa theo nhãn tiết ở cột A (`Tiết 1–5` là Ca Sáng, `Tiết 6–10` là Ca Chiều).
- Tính ngày thực tế liên tục từng ngày (`current_date += timedelta(days=1)` / `addDays`) bắt đầu từ `Date_Begin`.
- Chuẩn hóa mã môn học (in hoa, bỏ khoảng trắng thừa) và lọc bỏ ô trống hoặc chuỗi ghi chú sự kiện/ngày nghỉ (ví dụ: `"Nghỉ lễ 2/9"`, `"Khai giảng K22"`).
- Gom danh sách các môn học duy nhất và cho phép người dùng nhập/cập nhật tên Giảng viên (`Lecturer`) cho từng môn.
- Sắp xếp buổi học theo trình tự thời gian tăng dần và đánh số thứ tự buổi học (`Buổi học`: `1, 2, 3...`).
- Xuất file Excel `<Class>_<Subject>.xlsx` với sheet `Sheet1` gồm đúng 7 cột chuẩn tiếng Việt (`Ngày`, `Ca học`, `Tên phòng`, `Giảng viên`, `Mã môn`, `Buổi học`, `Tên lớp`), cột `Ngày` kiểu `datetime` (`yyyy-mm-dd hh:mm:ss`, giờ `00:00:00`), `Ca học` & `Buổi học` kiểu số nguyên, các cột còn lại kiểu text, bỏ cột `Term`.
- Tạo file `Schedule.xlsx` mẫu (17 tuần ca chiều, 21 tuần ca sáng) để kiểm thử.

## 5. Công nghệ đang sử dụng

### Thành phần Web App (`src/`)
- **Framework UI**: React `^19.0.1`, TypeScript `^7.0.2`
- **Build & Dev Server**: Vite `^8.3.0`, `@vitejs/plugin-react` `^6.1.1`
- **Styling & Icons**: Tailwind CSS `^4.3.3` (`@tailwindcss/vite`), `lucide-react` `^0.546.0`
- **Xử lý Excel & Nén ZIP phía trình duyệt**: `exceljs` `^4.4.0`, `jszip` `^3.10.2`
- **Thư viện có sẵn trong `package.json` nhưng chưa dùng trực tiếp trong code hiện tại**: `@google/genai`, `express`, `dotenv`, `motion`

### Thành phần Python Desktop (`python_app/`)
- **Ngôn ngữ**: Python 3 (đã kiểm tra trên môi trường là Python `3.11.2`)
- **GUI**: `tkinter` / `ttk` (thư viện chuẩn Python)
- **Xử lý Excel & Bảng dữ liệu**: `openpyxl>=3.1.2`, `pandas>=2.0.0`
- **Xử lý chuỗi & ngày tháng**: `re`, `datetime`, `dataclasses`, `pathlib`, `argparse` (thư viện chuẩn Python)
