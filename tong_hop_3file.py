"""
Tổng hợp dữ liệu từ 3 file Excel (cùng cấu trúc cột) thành một file.
"""
from pathlib import Path

from excel_merge import merge_excel_files

# Thư mục chứa script (đặt 3 file .xlsx cùng thư mục hoặc sửa đường dẫn bên dưới)
BASE = Path(__file__).resolve().parent

INPUT_FILES = [
    BASE / "demo_file_1.xlsx",
    BASE / "demo_file_2.xlsx",
    BASE / "demo_file_3.xlsx",
]

OUTPUT_FILE = BASE / "tong_hop_ket_qua.xlsx"


def main() -> None:
    for path in INPUT_FILES:
        if not path.exists():
            raise FileNotFoundError(f"Không tìm thấy file: {path}")
    result = merge_excel_files(INPUT_FILES)
    result.to_excel(OUTPUT_FILE, index=False)
    print(f"OK: {len(result)} rows -> {OUTPUT_FILE.name}")


if __name__ == "__main__":
    main()
