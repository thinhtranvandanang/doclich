# 09. HƯỚNG DẪN TIẾP QUAN CHO AI CODING AGENT MỚI

## 1. Quy trình bắt buộc trước khi sửa bất kỳ dòng code nào
1. Đọc toàn bộ thư mục `AI_PROJECT_MEMORY/` theo thứ tự từ `00` đến `08`.
2. Nắm rõ:
   - Mục tiêu kép của dự án: ứng dụng Python Desktop (`python_app/`) và giao diện Web (`src/`) phải giữ **đồng bộ thuật toán quét động và quy tắc xuất Excel 8 cột**.
   - Các quyết định đã được người dùng xác nhận trong `01_YEU_CAU.md` và `03_QUYET_DINH_THIET_KE.md` (đặc biệt: **không tự ý bật lại 2 menu `Mã nguồn Python` và `Cơ chế quét động` đã ẩn** nếu người dùng không yêu cầu).
3. Trước khi lập trình: ghi nhận nhiệm vụ mới vào `04_NHAT_KY_PHAT_TRIEN.md` với trạng thái `ĐANG THỰC HIỆN`.
4. Sau khi lập trình: chạy kiểm tra build/lint/syntax rồi cập nhật đồng bộ các file `04`, `05`, `06`, `07`, `08` (và `02`, `03` nếu có thay đổi kiến trúc).

## 2. Cách chạy dự án

### A. Chạy Web App (trên port 3000)
```bash
npm install
npm run dev
```
Build bản production:
```bash
npm run build
```

### B. Chạy Python Desktop App (trên máy có màn hình GUI)
```bash
pip install -r python_app/requirements.txt
python python_app/schedule_splitter.py
```
Sinh file `Schedule.xlsx` mẫu (17 tuần & 21 tuần) để kiểm thử:
```bash
python python_app/generate_sample_schedule.py
```
Chuyển đổi file nguồn sang mẫu 7 cột tiếng Việt (`Sheet1`):
```bash
python python_app/convert_to_template.py <input.xlsx_hoac_thu_muc> <output.xlsx_hoac_thu_muc>
```

## 3. Cấu hình môi trường
- File mẫu biến môi trường: `.env.example` (chứa `GEMINI_API_KEY`, `APP_URL` — hiện tại ứng dụng **không sử dụng** Gemini API hay biến môi trường bí mật nào).
- **Tuyệt đối không** ghi API key, token, mật khẩu vào bất kỳ file nào trong `AI_PROJECT_MEMORY/`.
- Lưu ý môi trường container AI Studio: `vite.config.ts` tắt HMR khi `DISABLE_HMR=true`. Trong container hiện có Python `3.11.2` nhưng chưa cài `openpyxl` và `pandas`.

## 4. Cách kiểm tra hệ thống
1. Kiểm tra kiểu TypeScript:
   ```bash
   npm run lint
   ```
   *(Chạy `tsc --noEmit`)*
2. Kiểm tra build Vite:
   ```bash
   npm run build
   ```
3. Kiểm tra cú pháp Python:
   ```bash
   python3 -m py_compile python_app/schedule_splitter.py python_app/generate_sample_schedule.py python_app/convert_to_template.py
   ```
4. Kiểm thử logic parser/exporter bằng dữ liệu mẫu sinh tự động (qua `npx tsx`) hoặc file `.xlsx` thật từ người dùng.

## 5. Các nguyên tắc phải tuân thủ
- Không tự ý xóa quyết định người dùng đã xác nhận (`ẩn menu Mã nguồn Python`, `ẩn menu Cơ chế quét động`, quy tắc xuất Excel, quét động mọi số tuần).
- Không ghi nhận trạng thái `HOÀN THÀNH` cho chức năng chưa có bằng chứng kiểm tra thực tế (phân biệt rõ `CHƯA XÁC MINH` / `BỊ CHẶN` như việc chạy Tkinter GUI hoặc `pandas + openpyxl` trong container headless).
- Khi sửa logic bóc tách thời khóa biểu (Regex tiêu đề, lọc mã môn, xử lý merge cells, định dạng cột xuất), **phải cân nhắc cập nhật đồng bộ cả `python_app/schedule_splitter.py` và `src/utils/scheduleEngine.ts`** (và `python_app/convert_to_template.py` nếu người dùng chọn hợp nhất mẫu 7 cột), trừ khi người dùng chỉ định rõ chỉ sửa một phía.

## 6. Nhiệm vụ tiếp theo nên thực hiện
1. Xác nhận với người dùng xem có muốn tích hợp mẫu xuất 7 cột tiếng Việt (`Sheet1`: `Ngày`, `Ca học`, `Tên phòng`, `Giảng viên`, `Mã môn`, `Buổi học`, `Tên lớp`) trực tiếp vào `schedule_splitter.py` và Web App thay cho mẫu 8 cột tiếng Anh cũ hay không.
2. Nếu người dùng cung cấp file `Schedule.xlsx` thực tế: kiểm thử ngay với parser Python và Web để rà soát `Merged Cells`, biến thể tiêu đề A1 hoặc mã môn học đặc biệt.
3. Hỏi/xác nhận với người dùng xem có muốn gỡ hẳn code tab ẩn (`python`, `architecture`) trong `src/App.tsx` hay giữ nguyên.
