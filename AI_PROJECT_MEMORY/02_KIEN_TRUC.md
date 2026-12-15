# 02. KIẾN TRÚC HỆ THỐNG

## 1. Kiến trúc hệ thống thực tế
Dự án hiện tồn tại dưới dạng **hai ứng dụng đồng bộ về thuật toán lõi** trong cùng một repository:
1. **Web Application (SPA Client-side)**: Chạy trên Vite + React (port `3000`), xử lý toàn bộ đọc/phân tích/xuất Excel ngay tại trình duyệt bằng `ExcelJS` và `JSZip`. Không dùng backend API riêng.
2. **Python Desktop Application (`python_app/`)**: Ứng dụng độc lập dùng Tkinter GUI + OpenPyXL để chạy offline trên máy tính cá nhân.

## 2. Frontend (`src/`)
- **Entry point**: `index.html` nạp Google Fonts (`DM Sans`, `Plus Jakarta Sans`, `JetBrains Mono`) và mount `/src/main.tsx` -> `/src/App.tsx`.
- **Giao diện (`src/App.tsx`)**:
  - **Header**: Logo text `Schedule Splitter`, 2 nút chuyển tab đang hiển thị (`Xử lý Excel`, `Xem trước lịch`), và nút CTA chính `Chọn file Schedule.xlsx`. *(2 tab `python` và `architecture` vẫn tồn tại trong code điều kiện render nhưng đã ẩn menu điều hướng theo yêu cầu).*
  - **Tab `processor` (Xử lý Excel)**:
    - Khu vực kéo-thả / chọn file `.xlsx`, nạp thử mẫu 17 tuần (`PC2204`) hoặc 21 tuần (`SE2102`), tải file mẫu `.xlsx`.
    - Lưới hiển thị metadata bóc tách tự động (`Class`, `Room`, `Term`, khoảng ngày, ca học, tổng thời lượng, danh sách các khối tuần đã quét động, danh sách ghi chú đã lọc).
    - Bảng phân công Giảng viên theo từng môn học và các nút xuất từng file `.xlsx` hoặc xuất toàn bộ `.zip`.
  - **Tab `preview` (Xem trước lịch)**:
    - Bộ chọn môn học dạng segmented tabs, ô tìm kiếm nhanh theo ngày (`dd/mm/yyyy` hoặc `yyyy-mm-dd`), tiết, buổi, giảng viên và bảng 7 cột tiếng Việt (`Ngày`, `Ca học`, `Tên phòng`, `Giảng viên`, `Mã môn`, `Buổi học`, `Tên lớp`) hiển thị ngày dạng `YYYY-MM-DD 00:00:00` khớp với file xuất.
- **Styling (`src/index.css`)**: Tailwind CSS v4 (`@import "tailwindcss";`) kết hợp lớp `.tabular-nums` và font biến CSS.

## 3. Backend
- **Không có Backend đang chạy**: Mặc dù `package.json` có cài đặt sẵn `express`, `dotenv`, `@google/genai`, `tsx` từ template gốc của Google AI Studio Build, hệ thống hiện tại **không có file `server.ts`** và **không gọi bất kỳ route `/api/*` hay Gemini API nào**.
- Toàn bộ xử lý tập tin Excel được thực hiện hoàn toàn ở phía client (`Browser`) hoặc cục bộ (`Python Desktop`).

## 4. Database
- **Không sử dụng Database**: Không có Firebase, Cloud SQL hay `localStorage` lưu phiên làm việc. Trạng thái dữ liệu được lưu tạm trong React state (`useState`) trên trình duyệt hoặc biến thành viên trong class `ScheduleSplitterApp` của Python.

## 5. API
- **Không có API nội bộ hay API bên ngoài** được gọi lúc runtime (ngoại trừ việc tải Google Fonts từ `fonts.googleapis.com` trong `index.html`).

## 6. Các Module chính

### A. Module Web Engine (`src/utils/scheduleEngine.ts`)
- `parseScheduleBuffer(buffer: ArrayBuffer)`: Đọc workbook bằng `ExcelJS`, gọi `parseHeaderMetadata` và thực hiện vòng lặp quét động theo dòng.
- `parseHeaderMetadata(ws)`: Dùng Regex trích xuất `Term`, `DateBegin`, `DateEnd`, `ClassName`, `Room`.
- `detectBlockDayColumns(ws, weekdayRow, blockHeaderText)`: Đếm động số cột ngày (7, 14, 21...) theo nhãn thứ/CN hoặc nhãn `Tuần X-Y`.
- `normalizeAndValidateSubject(raw)`: Lọc dấu tiếng Việt, từ khóa không phải môn học (`NGHI`, `LE`, `HOLIDAY`, `EXAM`, ...), kiểm tra mẫu mã môn `^[A-Z]{2,8}[-_]?[A-Z0-9]*\d[A-Z0-9]*$`.
- `getSubjectSessions(parseResult, subject, lecturerName)`: Sắp xếp theo ngày & tiết tăng dần và gán `sessionNo`.
- `exportSubjectWorkbookBuffer(...)` & `exportAllSubjectsZip(...)`: Tạo file `.xlsx` với sheet `Sheet1` gồm 7 cột tiếng Việt (`Ngày` dùng `Date.UTC` + `numFmt = 'yyyy-mm-dd hh:mm:ss'`, `Ca học` & `Buổi học` kiểu số nguyên `numFmt = '0'`, các cột còn lại kiểu text `numFmt = '@'`), đóng gói `.zip`.
- `generateSampleScheduleBuffer(...)`: Sinh workbook mẫu 17 tuần / 21 tuần để kiểm thử ngay trên trình duyệt.

### B. Module Python Desktop (`python_app/schedule_splitter.py`)
- **Data models**: `ScheduleMetadata`, `SessionRecord`, `ParseResult`.
- **Core parser**: `parse_header_metadata`, `normalize_and_validate_subject`, `_detect_block_day_columns`, `scan_schedule_workbook`.
- **Exporter**: `export_subject_schedules` xuất sheet `Sheet1` gồm 7 cột tiếng Việt (`Ngày` kiểu `datetime` `yyyy-mm-dd hh:mm:ss` giờ `00:00:00`, `Ca học` & `Buổi học` kiểu `int`, các cột còn lại kiểu `str`, giữ định dạng bảng tính gọn đẹp).
- **GUI**: Lớp `ScheduleSplitterApp` xây dựng bằng `tkinter` + `ttk.Treeview`, hỗ trợ chọn file, chỉnh sửa nhanh giảng viên trực tiếp bằng phím `Enter` để nhảy sang môn kế tiếp, chọn thư mục xuất và thông báo kết quả.

### C. Module tạo mẫu kiểm thử Python (`python_app/generate_sample_schedule.py`)
- `create_sample_schedule(output_path, total_weeks, is_afternoon)`: Tạo `Schedule_17_Weeks.xlsx` (ca chiều) và `Schedule_21_Weeks.xlsx` (ca sáng).

### D. Module chuyển đổi sang mẫu 7 cột tiếng Việt (`python_app/convert_to_template.py`)
- `parse_excel_date_to_datetime(value)`: Parse chuỗi ngày `dd/mm/yyyy` hoặc giá trị ngày sẵn có thành `datetime(year, month, day, 0, 0, 0)`.
- `convert_schedule_dataframe_to_xlsx(df_source, output_path)`: Ánh xạ 7 cột nguồn (`Date`, `Slot`, `Room`, `Lecturer`, `Subject`, `Session No.`, `Class`) sang `Ngày`, `Ca học`, `Tên phòng`, `Giảng viên`, `Mã môn`, `Buổi học`, `Tên lớp` trên sheet `Sheet1`, bỏ `Term`, đặt `number_format = "yyyy-mm-dd hh:mm:ss"` cho cột A, ép `int` cho `Ca học` & `Buổi học`, giữ `str` cho các cột còn lại.
- `convert_excel_file(...)` & `convert_directory(...)`: Đọc 1 file hoặc hàng loạt file `.xlsx` bằng `pandas.read_excel(..., keep_default_na=False)` và xuất sang file chuẩn mẫu.

## 7. Cấu trúc thư mục hiện tại

```text
/
├── .env.example                    # Khai báo biến môi trường mẫu (GEMINI_API_KEY, APP_URL)
├── .gitignore                      # Quy tắc ignore của Git
├── index.html                      # HTML entry point & cấu hình font
├── metadata.json                   # Thông tin applet AI Studio
├── package.json                    # Khai báo dependencies & scripts (dev, build, lint)
├── tsconfig.json                   # Cấu hình TypeScript
├── vite.config.ts                  # Cấu hình Vite + React + Tailwind + copy src/assets
├── AI_PROJECT_MEMORY/              # Thư mục bộ nhớ phát triển dự án
└── python_app/
    ├── README.md                   # Hướng dẫn cài đặt và chạy bản Python Desktop
    ├── requirements.txt            # Phụ thuộc Python (openpyxl>=3.1.2, pandas>=2.0.0)
    ├── schedule_splitter.py        # Chương trình chính Tkinter + OpenPyXL (989 dòng)
    ├── generate_sample_schedule.py # Script sinh file Schedule mẫu 17 & 21 tuần
    └── convert_to_template.py      # Script pandas + openpyxl xuất mẫu 7 cột tiếng Việt
└── src/
    ├── App.tsx                     # Giao diện React chính (987 dòng)
    ├── index.css                   # Tailwind CSS v4 + biến font + tabular-nums
    ├── main.tsx                    # Entry mount React
    ├── vite-env.d.ts               # Khai báo type import ?raw cho *.py và *.txt
    └── utils/
        └── scheduleEngine.ts       # Bộ phân tích & xuất Excel bằng ExcelJS + JSZip
```
