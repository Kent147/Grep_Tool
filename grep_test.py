import os
import pandas as pd

# Hỏi input
folder = input("Nhập đường dẫn folder: ").strip('"').strip()
keyword = input("Nhập text muốn grep: ").strip()
ext = input("Nhập đuôi file muốn tìm (vd: .xlsx, .csv, .txt): ").strip()

# Hàm grep trong Excel
def grep_excel(file_path, keyword):
    try:
        df = pd.read_excel(file_path, dtype=str, header=None)  # đọc tất cả sheet
        for i, row in df.iterrows():
            for cell in row:
                if keyword.lower() in str(cell).lower():
                    print(f"[FOUND] {file_path}")
                    print(f"=> Dòng {i+1}: {cell}")
    except Exception as e:
        print(f"Lỗi đọc file {file_path}: {e}")

# Hàm grep trong CSV/TXT
def grep_text(file_path, keyword):
    try:
        with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
            for i, line in enumerate(f, 1):
                if keyword.lower() in line.lower():
                    print(f"[FOUND] {file_path}")
                    print(f"=> Dòng {i}: {line.strip()}")
    except Exception as e:
        print(f"Lỗi đọc file {file_path}: {e}")

# Duyệt folder
for root, dirs, files in os.walk(folder):
    for file in files:
        if file.endswith(ext):
            file_path = os.path.join(root, file)
            if ext in [".xlsx", ".xls"]:
                grep_excel(file_path, keyword)
            else:
                grep_text(file_path, keyword)
