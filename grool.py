import os
import openpyxl

def search_excel_in_folder(folder, keyword):
    keyword = keyword.lower()
    for root, _, files in os.walk(folder):
        for file in files:
            if file.endswith(".xlsx"):
                filepath = os.path.join(root, file)
                try:
                    wb = openpyxl.load_workbook(filepath, data_only=True)
                    for sheet in wb.sheetnames:
                        ws = wb[sheet]
                        for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                            for col_idx, cell in enumerate(row, start=1):
                                if cell and keyword in str(cell).lower():
                                    print(f"[FOUND] {filepath} \n| Sheet:{sheet} | Row:{row_idx} Col:{col_idx} | Value:{cell}")
                except Exception as e:
                    print(f"[ERROR] {filepath}: {e}")

# 🔹 Example: tìm trong thư mục ./data với từ khóa "hello"
#search_excel_in_folder("C:\\Users\\09204090560\\OneDrive - 株式会社ヴィンクス\\Nguyen Thi Thuy Nhu さんのファイル - VVC\\現行設計書_バッチ_TaiLieuGoc\\030_運用設計★\\", "JRA503")
search_excel_in_folder("C:\\Users\\09204090560\\OneDrive - 株式会社ヴィンクス\\Nguyen Thi Thuy Nhu さんのファイル - VVC\\040_Pgm開発・単体テスト★\\030_テスト結果_エビデンス\\030_テスト結果_エビデンス\\0110_バッチ(CPGM)\\Code", "make:")
