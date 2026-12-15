"""
Chuyển đổi các tập tin lịch học nguồn (.xlsx) sang định dạng tập tin mẫu chuẩn (7 cột tiếng Việt)
sử dụng pandas + openpyxl.

Quy cách đầu ra:
- Tên sheet: Sheet1
- Dòng 1 (A1:G1): Ngày | Ca học | Tên phòng | Giảng viên | Mã môn | Buổi học | Tên lớp
- Bỏ cột Term, giữ nguyên toàn bộ số dòng và số thứ tự buổi học (Session No.) từ nguồn.
- Cột Ngày: kiểu dữ liệu datetime thật trong Excel (giờ luôn là 00:00:00),
  number_format = "yyyy-mm-dd hh:mm:ss" (hiển thị dạng 2026-12-28 00:00:00).
- Cột Ca học, Buổi học: kiểu số nguyên (int).
- Cột Tên phòng, Giảng viên, Mã môn, Tên lớp: kiểu chuỗi (text).
"""

from __future__ import annotations

import argparse
import re
from datetime import date, datetime
from pathlib import Path
from typing import List, Union

import openpyxl
import pandas as pd


TARGET_SHEET_NAME = "Sheet1"
TARGET_HEADERS = [
    "Ngày",
    "Ca học",
    "Tên phòng",
    "Giảng viên",
    "Mã môn",
    "Buổi học",
    "Tên lớp",
]

SOURCE_TO_TARGET_MAP = {
    "Date": "Ngày",
    "Slot": "Ca học",
    "Room": "Tên phòng",
    "Lecturer": "Giảng viên",
    "Subject": "Mã môn",
    "Session No.": "Buổi học",
    "Class": "Tên lớp",
}

DATE_NUMBER_FORMAT = "yyyy-mm-dd hh:mm:ss"
DDMMYYYY_RE = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})(?:\s+.*)?$")


def parse_excel_date_to_datetime(value: object) -> datetime:
    """
    Chuyển đổi giá trị ngày từ nguồn thành đối tượng datetime với giờ 00:00:00.
    Ưu tiên parse đúng định dạng text dd/mm/yyyy trước khi fallback.
    """
    if value is None or pd.isna(value):
        raise ValueError("Giá trị cột Date bị trống (NaN/None).")

    # Nếu đã là datetime hoặc pd.Timestamp
    if isinstance(value, pd.Timestamp):
        dt = value.to_pydatetime()
        return datetime(dt.year, dt.month, dt.day, 0, 0, 0)
    if isinstance(value, datetime):
        return datetime(value.year, value.month, value.day, 0, 0, 0)
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day, 0, 0, 0)

    text = str(value).strip()
    if not text:
        raise ValueError("Giá trị cột Date là chuỗi rỗng.")

    # Trường hợp text dạng dd/mm/yyyy (hoặc dd/mm/yyyy HH:MM:SS)
    match = DDMMYYYY_RE.match(text)
    if match:
        day, month, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
        return datetime(year, month, day, 0, 0, 0)

    # Fallback cho các định dạng chuẩn khác (ví dụ yyyy-mm-dd)
    parsed = pd.to_datetime(text, dayfirst=True)
    dt = parsed.to_pydatetime()
    return datetime(dt.year, dt.month, dt.day, 0, 0, 0)


def to_clean_text(value: object) -> str:
    """Giữ nguyên giá trị dạng text từ nguồn, xử lý trường hợp ô trống."""
    if value is None or pd.isna(value):
        return ""
    return str(value)


def to_strict_int(value: object, column_name: str, row_index: int) -> int:
    """Ép kiểu số nguyên (int) cho Ca học và Buổi học."""
    if value is None or pd.isna(value) or str(value).strip() == "":
        raise ValueError(
            f"Thiếu giá trị số nguyên tại cột '{column_name}', dòng dữ liệu {row_index + 2}."
        )
    try:
        return int(float(str(value).strip()))
    except (ValueError, TypeError) as exc:
        raise ValueError(
            f"Giá trị không phải số nguyên tại cột '{column_name}', dòng dữ liệu {row_index + 2}: {value!r}"
        ) from exc


def convert_schedule_dataframe_to_xlsx(df_source: pd.DataFrame, output_path: Union[str, Path]) -> Path:
    """
    Ánh xạ DataFrame nguồn sang đúng cấu trúc 7 cột mẫu và ghi ra file .xlsx bằng openpyxl.
    Không thêm cột, không bớt dòng, không thêm tiêu đề phụ hay ghi chú.
    """
    df = df_source.copy()
    df.columns = [str(col).strip() for col in df.columns]

    required_source_cols = list(SOURCE_TO_TARGET_MAP.keys())
    missing_cols = [col for col in required_source_cols if col not in df.columns]
    if missing_cols:
        raise KeyError(f"Thiếu cột bắt buộc trong tập tin nguồn: {missing_cols}")

    # Chọn đúng 7 cột nguồn (bỏ cột Term và các cột khác nếu có)
    df_mapped = df[required_source_cols].rename(columns=SOURCE_TO_TARGET_MAP)

    # Tạo workbook mới với tên sheet chính xác là 'Sheet1'
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = TARGET_SHEET_NAME

    # Dòng 1: Ghi chính xác 7 tiêu đề cột A -> G
    ws.append(TARGET_HEADERS)

    # Ghi từng dòng dữ liệu theo đúng thứ tự nguồn (không sort lại, không đánh lại Buổi học)
    for row_idx, (_, row) in enumerate(df_mapped.iterrows()):
        excel_row = row_idx + 2  # Dòng 1 là tiêu đề

        ngay_dt = parse_excel_date_to_datetime(row["Ngày"])
        ca_hoc = to_strict_int(row["Ca học"], "Slot", row_idx)
        ten_phong = to_clean_text(row["Tên phòng"])
        giang_vien = to_clean_text(row["Giảng viên"])
        ma_mon = to_clean_text(row["Mã môn"])
        buoi_hoc = to_strict_int(row["Buổi học"], "Session No.", row_idx)
        ten_lop = to_clean_text(row["Tên lớp"])

        # Cột A: Ngày (datetime thật trong Excel + format yyyy-mm-dd hh:mm:ss)
        c_date = ws.cell(row=excel_row, column=1, value=ngay_dt)
        c_date.number_format = DATE_NUMBER_FORMAT

        # Cột B: Ca học (integer)
        c_slot = ws.cell(row=excel_row, column=2, value=ca_hoc)
        c_slot.number_format = "0"

        # Cột C: Tên phòng (text)
        c_room = ws.cell(row=excel_row, column=3, value=ten_phong)
        c_room.number_format = "@"

        # Cột D: Giảng viên (text)
        c_lecturer = ws.cell(row=excel_row, column=4, value=giang_vien)
        c_lecturer.number_format = "@"

        # Cột E: Mã môn (text)
        c_subject = ws.cell(row=excel_row, column=5, value=ma_mon)
        c_subject.number_format = "@"

        # Cột F: Buổi học (integer - giữ nguyên từ nguồn)
        c_session = ws.cell(row=excel_row, column=6, value=buoi_hoc)
        c_session.number_format = "0"

        # Cột G: Tên lớp (text)
        c_class = ws.cell(row=excel_row, column=7, value=ten_lop)
        c_class.number_format = "@"

    out_file = Path(output_path)
    out_file.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_file))
    wb.close()
    return out_file


def convert_excel_file(
    input_path: Union[str, Path],
    output_path: Union[str, Path],
    sheet_name: Union[str, int] = 0,
) -> Path:
    """
    Đọc một file Excel nguồn (.xlsx) bằng pandas và xuất ra file .xlsx đúng mẫu 7 cột.
    Giữ nguyên kiểu text cho Room, Lecturer, Subject, Class.
    """
    text_columns_dtype = {
        "Term": str,
        "Room": str,
        "Lecturer": str,
        "Subject": str,
        "Class": str,
    }
    df_source = pd.read_excel(
        input_path,
        sheet_name=sheet_name,
        dtype=text_columns_dtype,
        keep_default_na=False,
    )
    return convert_schedule_dataframe_to_xlsx(df_source, output_path)


def convert_directory(
    input_dir: Union[str, Path],
    output_dir: Union[str, Path],
    pattern: str = "*.xlsx",
) -> List[Path]:
    """Chuyển đổi hàng loạt toàn bộ file .xlsx trong thư mục nguồn sang thư mục đích."""
    in_dir = Path(input_dir)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    exported_files: List[Path] = []
    for src_file in sorted(in_dir.glob(pattern)):
        if src_file.name.startswith("~$"):  # Bỏ qua file tạm của Excel
            continue
        dst_file = out_dir / src_file.name
        exported_files.append(convert_excel_file(src_file, dst_file))
    return exported_files


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Chuyển đổi file Excel nguồn sang đúng định dạng mẫu 7 cột tiếng Việt."
    )
    parser.add_argument("input", help="Đường dẫn file .xlsx hoặc thư mục nguồn")
    parser.add_argument("output", help="Đường dẫn file .xlsx hoặc thư mục đích")
    args = parser.parse_args()

    src = Path(args.input)
    if src.is_dir():
        files = convert_directory(src, args.output)
        print(f"Đã chuyển đổi {len(files)} file sang thư mục: {args.output}")
    else:
        out = convert_excel_file(src, args.output)
        print(f"Đã tạo file chuẩn mẫu: {out}")


if __name__ == "__main__":
    main()
