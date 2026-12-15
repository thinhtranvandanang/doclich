# 04. NHẬT KÝ PHÁT TRIỂN

> Ghi chú khôi phục: Nhật ký dưới đây được tổng hợp lại từ lịch sử các lượt làm việc có thể truy xuất trong phiên hiện tại. Những thông số không có log chi tiết được đánh dấu rõ.

---

## Phiên bản / Mốc 1 — Khởi tạo toàn bộ ứng dụng Python Tkinter & Web Preview
- **Ngày thực hiện**: 19/11/2026 (theo metadata phiên làm việc trước đó trong hội thoại)
- **Yêu cầu người dùng**:
  - Viết chương trình Python hoàn chỉnh có GUI Tkinter sử dụng `openpyxl`, `re`, `datetime`, `tkinter` để tự động đọc file `Schedule.xlsx`, bóc tách tiêu đề bằng Regex, quét động mọi khối tuần (15, 17, 21 tuần...), nhận diện ca học, lọc ghi chú, phân công giảng viên và xuất file `<Class>_<Subject>.xlsx` 8 cột chuẩn.
- **Kế hoạch thực hiện**:
  1. Thiết kế engine Python `python_app/schedule_splitter.py` gồm parser động, bộ xuất `openpyxl` và GUI Tkinter.
  2. Tạo script sinh dữ liệu mẫu 17 tuần và 21 tuần (`python_app/generate_sample_schedule.py`).
  3. Tạo giao diện Web tương ứng (`src/utils/scheduleEngine.ts` + `src/App.tsx`) sử dụng `exceljs` và `jszip` để kiểm thử ngay trên trình duyệt.
- **Những thay đổi đã thực hiện**:
  - Cài đặt `exceljs` và `jszip` vào `package.json`.
  - Xây dựng đầy đủ thuật toán Regex, quét động khối tuần, lọc ghi chú, đánh số buổi học và xuất Excel 8 cột ở cả Python và TypeScript.
- **Các file đã thêm / sửa**:
  - Thêm mới: `python_app/schedule_splitter.py`, `python_app/generate_sample_schedule.py`, `python_app/requirements.txt`, `python_app/README.md`, `src/utils/scheduleEngine.ts`, `src/vite-env.d.ts`.
  - Cập nhật: `package.json`, `metadata.json`, `index.html`, `src/index.css`, `src/App.tsx`.
- **Kết quả kiểm tra**:
  - `python3 -m py_compile python_app/schedule_splitter.py python_app/generate_sample_schedule.py`: Thành công (syntax hợp lệ).
  - Kiểm thử logic TypeScript qua `npx tsx` với mẫu 17 tuần (`PC2204`, 6 khối, Ca Chiều Tiết 6–10, 5 môn, 253 buổi, lọc 5 ghi chú, xuất `PC2204_CSI104.xlsx` 8.062 bytes) và mẫu 21 tuần (`SE2102`, 7 khối, Ca Sáng Tiết 1–5, 5 môn, 250 buổi): Thành công.
  - `npm run build` (`compile_applet`) & `tsc --noEmit` (`lint_applet`): Thành công (sau khi sửa lỗi kiểu `vertical: 'center'` -> `'middle'` trong `src/utils/scheduleEngine.ts`).
  - **Chưa kiểm tra**: Chạy thực tế GUI Tkinter và `openpyxl` (vì môi trường Linux container báo `ModuleNotFoundError: No module named 'openpyxl'`).
- **Công việc còn dang dở**: Kiểm thử với file `Schedule.xlsx` thực tế từ người dùng.

---

## Phiên bản / Mốc 2 — Ẩn menu "Mã nguồn Python"
- **Ngày thực hiện**: 19/11/2026
- **Yêu cầu người dùng**: `ẩn menu Mã nguồn Python`
- **Kế hoạch thực hiện**: Gỡ nút tab `Mã nguồn Python` trên thanh điều hướng desktop, mobile và nút `Lấy mã nguồn Python Tkinter` trên màn hình chính.
- **Các file đã sửa**: `src/App.tsx` (bỏ import `Code2` và 3 nút điều hướng tới tab `python`).
- **Kết quả kiểm tra**: `compile_applet` và `lint_applet` (`tsc --noEmit`) đều pass.
- **Công việc còn dang dở**: Không có.

---

## Phiên bản / Mốc 3 — Ẩn menu "Cơ chế quét động"
- **Ngày thực hiện**: 19/11/2026
- **Yêu cầu người dùng**: `ẩn menu Cơ chế quét động`
- **Kế hoạch thực hiện**: Gỡ nút tab `Cơ chế quét động` (desktop) và `Quét động` (mobile) khỏi `<header>` trong `src/App.tsx`.
- **Các file đã sửa**: `src/App.tsx`.
- **Kết quả kiểm tra**: `compile_applet` và `lint_applet` (`tsc --noEmit`) đều pass.
- **Công việc còn dang dở**: Không có.

---

## Phiên bản / Mốc 4 — Thiết lập hệ thống AI Project Memory (Nhiệm vụ hiện tại)
- **Ngày thực hiện**: 14/12/2026
- **Yêu cầu người dùng**: Thiết lập cơ chế lưu trữ ngữ cảnh phát triển lâu dài trong thư mục `AI_PROJECT_MEMORY/` gồm 10 file tài liệu tiếng Việt, dựa trên phân tích source code hiện có và không thay đổi source code hiện tại.
- **Kế hoạch thực hiện**:
  1. Kiểm tra toàn bộ cấu trúc thư mục và đọc các file mã nguồn thực tế (`package.json`, `metadata.json`, `src/App.tsx`, `src/utils/scheduleEngine.ts`, `python_app/*`).
  2. Tạo thư mục `AI_PROJECT_MEMORY/` và viết đầy đủ 10 file tài liệu từ `00_TONG_QUAN_DU_AN.md` đến `09_HUONG_DAN_TIEP_QUAN.md`.
  3. Kiểm tra lại sự tồn tại và nội dung các file đã tạo; bảo đảm không thay đổi bất kỳ file source code nào.
- **Các file đã thêm**: 10 file markdown trong `AI_PROJECT_MEMORY/`.
- **Các file source code đã sửa**: Không có (`0` file).
- **Kết quả kiểm tra**: Đã kiểm tra sự tồn tại và dung lượng của toàn bộ 10 file trong `AI_PROJECT_MEMORY/` (tổng 41 KB, 365 dòng); `0` file source code bị thay đổi.
- **Công việc còn dang dở**: Chờ người dùng xác nhận các điểm mở (nếu có) và cung cấp file `Schedule.xlsx` thực tế để test thực địa.

---

## Phiên bản / Mốc 5 — Tạo script Python (`pandas + openpyxl`) xuất file `.xlsx` theo mẫu 7 cột tiếng Việt
- **Ngày thực hiện**: 14/12/2026
- **Yêu cầu người dùng**: Trả về mã Python hoàn chỉnh sử dụng `pandas + openpyxl` để tạo file `.xlsx` đúng cấu trúc mẫu (`Sheet1`, 7 cột tiếng Việt `Ngày`, `Ca học`, `Tên phòng`, `Giảng viên`, `Mã môn`, `Buổi học`, `Tên lớp`, bỏ `Term`, cột `Ngày` kiểu `datetime` chuẩn `yyyy-mm-dd hh:mm:ss` phần giờ `00:00:00`, parse `dd/mm/yyyy` nếu nguồn là text, `Ca học` & `Buổi học` là `int`, các cột còn lại kiểu text, giữ nguyên thứ tự buổi học từ nguồn).
- **Kế hoạch thực hiện**:
  1. Tạo `python_app/convert_to_template.py` gồm parser ngày `dd/mm/yyyy`, ép kiểu chuẩn và ghi trực tiếp vào `openpyxl` kèm CLI `argparse`.
  2. Cập nhật `python_app/requirements.txt` bổ sung `pandas>=2.0.0`.
  3. Kiểm tra cú pháp Python và kiểm tra build/lint Web App.
- **Những thay đổi đã thực hiện**:
  - Thêm mới `python_app/convert_to_template.py` hỗ trợ chuyển đổi 1 dataframe, 1 file `.xlsx` hoặc cả thư mục `.xlsx`.
  - Dùng `keep_default_na=False` và `dtype` chuỗi cho `Term, Room, Lecturer, Subject, Class` khi đọc qua `pandas.read_excel` để bảo toàn giá trị chuỗi gốc (như số 0 đầu hoặc `"N/A"`).
  - Cập nhật `python_app/requirements.txt` thêm `pandas>=2.0.0`.
- **Các file đã thêm / sửa**:
  - Thêm mới: `python_app/convert_to_template.py`.
  - Sửa: `python_app/requirements.txt`.
- **Kết quả kiểm tra**:
  - `python3 -m py_compile python_app/convert_to_template.py python_app/schedule_splitter.py python_app/generate_sample_schedule.py`: Thành công (`Python py_compile OK`).
  - `npm run build` & `npm run lint` (`tsc --noEmit`): Thành công.
  - **Chưa xác minh thực thi**: Container chưa cài `pandas` và `openpyxl` (`ModuleNotFoundError: No module named 'pandas'`), nên chưa chạy tạo file `.xlsx` thực tế trong container.
- **Công việc còn dang dở**: Chờ người dùng chạy thử trên máy có cài `pandas` + `openpyxl` và xác nhận có muốn tích hợp định dạng 7 cột tiếng Việt này trực tiếp vào `schedule_splitter.py` và Web App hay không.

---

## Phiên bản / Mốc 6 — Tích hợp chuẩn xuất 7 cột tiếng Việt vào `schedule_splitter.py` và Web App
- **Ngày thực hiện**: 14/12/2026
- **Yêu cầu người dùng**: Xác nhận (`"có"`) tích hợp định dạng xuất 7 cột tiếng Việt (`Sheet1`, cột A: `Ngày` kiểu `datetime` format `yyyy-mm-dd hh:mm:ss`, `Ca học`, `Tên phòng`, `Giảng viên`, `Mã môn`, `Buổi học`, `Tên lớp`, bỏ cột `Term`) trực tiếp vào `schedule_splitter.py` và giao diện Web.
- **Kế hoạch thực hiện**:
  1. Cập nhật `export_subject_schedules` trong `python_app/schedule_splitter.py` xuất sheet `Sheet1` với 7 cột tiếng Việt, `datetime` thật giờ `00:00:00`, `int` cho `Ca học` & `Buổi học`, `str` cho các cột còn lại.
  2. Cập nhật `exportSubjectWorkbookBuffer` trong `src/utils/scheduleEngine.ts` dùng `Date.UTC` + `numFmt = 'yyyy-mm-dd hh:mm:ss'` và `Sheet1`.
  3. Cập nhật bảng xem trước 7 cột tiếng Việt trong `src/App.tsx`.
  4. Kiểm thử đọc lại file `.xlsx` xuất ra từ `ExcelJS`, chạy `py_compile`, `vite build` và `tsc --noEmit`.
- **Những thay đổi đã thực hiện**:
  - `python_app/schedule_splitter.py`: Đổi `EXPORT_SHEET_NAME = "Sheet1"`, `EXPORT_COLUMNS` 7 cột tiếng Việt, ép kiểu và set `number_format` tương ứng từng cột.
  - `src/utils/scheduleEngine.ts`: Thêm `formatDateYYYYMMDDMidnight`, cập nhật `exportSubjectWorkbookBuffer` xuất `Sheet1` 7 cột tiếng Việt với `Date.UTC` để chống lệch múi giờ.
  - `src/App.tsx`: Cập nhật bảng xem trước (`Xem trước lịch`) sang 7 cột tiếng Việt, hỗ trợ lọc cả định dạng `YYYY-MM-DD`.
- **Các file đã sửa**: `python_app/schedule_splitter.py`, `src/utils/scheduleEngine.ts`, `src/App.tsx`.
- **Kết quả kiểm tra**:
  - Kiểm thử `npx tsx` xuất `PC2204_CSI104.xlsx` và đọc ngược lại bằng `ExcelJS`: Sheet `['Sheet1']`, headers `['Ngày', 'Ca học', 'Tên phòng', 'Giảng viên', 'Mã môn', 'Buổi học', 'Tên lớp']`, 33 dòng (`1` header + `32` buổi), `A2` là `Date` `2026-09-09T00:00:00.000Z` với `numFmt: "yyyy-mm-dd hh:mm:ss"`, `Ca học`/`Buổi học` là `number` (`numFmt: "0"`), các cột còn lại là `string` (`numFmt: "@"`).
  - `python3 -m py_compile` cho cả 3 file Python: Thành công (`py_compile OK`).
  - `compile_applet` (`vite build`) & `lint_applet` (`tsc --noEmit`): Thành công.
- **Công việc còn dang dở**: Kiểm thử trực tiếp trên máy người dùng với file `Schedule.xlsx` thật và chạy thực tế GUI Tkinter.


