import os
import sys
import ctypes
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
from queue import Queue, Empty  # Import Empty directly
import time
import subprocess
import platform

def open_file(file_path):
    try:
        system = platform.system().lower()
        if system == 'windows':
            os.startfile(file_path)
        elif system == 'darwin':  # macOS
            subprocess.run(['open', file_path], check=True)
        elif system == 'linux':
            subprocess.run(['xdg-open', file_path], check=True)
        else:
            messagebox.showerror("Lỗi", "Hệ điều hành không được hỗ trợ")
    except Exception as e:
        messagebox.showerror("Lỗi", f"Không thể mở file: {str(e)}")

def update_progress(progress_var, status_label, total_files, processed_files):
    progress = (processed_files / total_files * 100) if total_files > 0 else 0
    progress_var.set(progress)
    status_label.config(text=f"Processed: {processed_files}/{total_files} files")
    
def batch_insert_results(result_queue, result_tree, progress_var, status_label):
    results = []
    while True:
        try:
            result = result_queue.get_nowait()
            if result is None:  # Dấu hiệu kết thúc
                break
            results.append(result)
            if len(results) >= 100:  # Số lượng kết quả trong một lần chèn
                for r in results:
                    result_tree.insert('', 'end', values=r[0], tags=r[1])
                results = []
                root.update()
        except Empty:  # Xử lý khi queue rỗng
            if results:  # Chèn các kết quả còn lại
                for r in results:
                    result_tree.insert('', 'end', values=r[0], tags=r[1])
                results = []
            root.update()
            time.sleep(0.1)
            continue
    # Chèn nốt kết quả cuối cùng
    for r in results:
        result_tree.insert('', 'end', values=r[0], tags=r[1])

def toggle_excel_columns(result_tree, show=False):
    # Ẩn/hiện cột Sheet và Column
    width_sheet = 100 if show else 0
    width_col = 45 if show else 0
    result_tree.column("sheet", width=width_sheet)
    result_tree.column("col", width=width_col)
    if show:
        result_tree.column("content", width=400)  # Thu hẹp content khi hiện sheet và col
    else:
        result_tree.column("content", width=600)  # Mở rộng content khi ẩn sheet và col
    
def grep_files():
    global search_in_progress, current_stop_event
    
    folder = folder_var.get()
    keyword = keyword_var.get()
    ext = ext_var.get()

    if not folder or not keyword or not ext:
        messagebox.showwarning("Thiếu dữ liệu", "Hãy nhập đủ folder, keyword và file extension")
        return

    if not ext.startswith("*."):
        ext = "*." + ext.lstrip(".")

    # Kiểm tra xem có file nào với extension được chỉ định không
    has_matching_files = False
    for current_root, _, files in os.walk(folder):
        if any(ext == "*.*" or f.endswith(ext[1:]) for f in files):
            has_matching_files = True
            break
    
    if not has_matching_files:
        messagebox.showinfo("Thông báo", f"Không tìm thấy file có đuôi {ext} trong thư mục {folder}")
        return

    # Đặt trạng thái tìm kiếm
    search_in_progress = True

    # Xóa kết quả cũ và ẩn cột Excel
    for item in result_tree.get_children():
        result_tree.delete(item)
    toggle_excel_columns(result_tree, False)

    # Biến đếm kết quả tìm được
    found_results = False
    def on_result_found():
        nonlocal found_results
        found_results = True

    # Biến kiểm tra có file Excel
    has_excel_files = False

    # Thêm thanh tiến trình và nhãn trạng thái trong frame mới
    progress_frame = ttk.Frame(frame)
    progress_frame.grid(row=3, column=0, columnspan=3, sticky="ew", padx=80)
    
    progress_var = tk.DoubleVar()
    progress_bar = ttk.Progressbar(progress_frame, variable=progress_var, maximum=100)
    progress_bar.pack(side="left", fill="x", expand=True)
    
    status_label = ttk.Label(progress_frame, text="Đang bắt đầu tìm kiếm...")
    status_label.pack(side="right", padx=(10, 0))  # Thêm padding bên trái 10px

    # Thay đổi nút thành Stop
    search_button.config(text="Stop", state="normal")

    result_queue = Queue()
    stop_search = threading.Event()  # Thêm event để dừng tìm kiếm
    current_stop_event = stop_search  # Lưu reference để có thể dừng từ bên ngoài

    def update_ui():
        global search_in_progress
        search_in_progress = False
        search_button.configure(text="Grep", state="normal")
        progress_frame.grid_remove()

    def search_worker():
        nonlocal has_excel_files
        counter = 1
        total_files = 0
        processed_files = 0

        # Đếm tổng số tệp trước
        for current_root, _, files in os.walk(folder):
            total_files += sum(1 for f in files if ext == "*.*" or f.endswith(ext[1:]))

        try:
            for current_root, _, files in os.walk(folder):
                if stop_search.is_set():  # Kiểm tra nếu cần dừng
                    break
                for file in files:
                    if stop_search.is_set():  # Kiểm tra nếu cần dừng
                        break
                    if ext == "*.*" or file.endswith(ext[1:]):
                        file_path = os.path.join(current_root, file)
                        try:
                            if file.endswith((".xlsx", ".xls")):
                                has_excel_files = True
                                root.after(0, lambda: toggle_excel_columns(result_tree, True))
                                xls = pd.ExcelFile(file_path)
                                for sheet_name in xls.sheet_names:
                                    try:
                                        df = pd.read_excel(xls, sheet_name=sheet_name, dtype=str)
                                        df.columns = [col if not str(col).startswith("Unnamed") else f" {idx+1}"
                                                    for idx, col in enumerate(df.columns)]
                                        for i, row in df.iterrows():
                                            for col in df.columns:
                                                val = str(row[col])
                                                if keyword in val:
                                                    result_queue.put(((counter, file, sheet_name, i+1, col, val), 
                                                                    (file_path,)))
                                                    counter += 1
                                                    on_result_found()
                                    except Exception as e:
                                        result_queue.put(((counter, file, sheet_name, "ERROR", "", str(e)),
                                                        (file_path,)))
                                        counter += 1
                            else:
                                with open(file_path, "r", errors="ignore") as f:
                                    for num, line in enumerate(f, 1):
                                        if keyword in line:
                                            result_queue.put(((counter, file, "", num, "", line.strip()),
                                                            (file_path,)))
                                            counter += 1
                                            on_result_found()
                        except Exception as e:
                            result_queue.put(((counter, file, "", "ERROR", "", str(e)),
                                            (file_path,)))
                            counter += 1
                        
                        processed_files += 1
                        root.after(0, update_progress, progress_var, status_label, 
                                 total_files, processed_files)

        except Exception as e:
            messagebox.showerror("Lỗi", str(e))
        finally:
            result_queue.put(None)  # Signal completion
            if not found_results and not stop_search.is_set():
                root.after(0, lambda: messagebox.showinfo("Thông báo", 
                    f"Không tìm thấy từ khóa '{keyword}' trong các file {ext} của thư mục {folder}"))
            elif stop_search.is_set():
                root.after(0, lambda: messagebox.showinfo("Thông báo", "Tìm kiếm đã bị dừng"))
            root.after(0, update_ui)  # Use the separate function for UI updates

    # Bắt đầu các luồng tìm kiếm và xử lý kết quả
    search_thread = threading.Thread(target=search_worker, daemon=True)
    result_thread = threading.Thread(target=batch_insert_results, 
                                   args=(result_queue, result_tree, progress_var, status_label),
                                   daemon=True)
    
    search_thread.start()
    result_thread.start()

def choose_folder():
    current_path = folder_var.get()
    initial_dir = current_path if current_path and os.path.isdir(current_path) else "/"
    folder_selected = filedialog.askdirectory(initialdir=initial_dir)
    if folder_selected:
        folder_var.set(folder_selected)
        # Di chuyển con trỏ về cuối và scroll
        folder_entry.icursor('end')
        folder_entry.xview_moveto(1)

# Cập nhật scroll text khi di chuyển con trỏ
def on_cursor_move(event=None):
    folder_entry.after(1, adjust_scroll)

def adjust_scroll():
    try:
        cursor_pos = folder_entry.index('insert')
        folder_entry.see(cursor_pos)
        folder_entry.xview_moveto(1)  # Luôn scroll về phải
    except:
        pass

def do_replace(replace_all=False):
    selected_items = result_tree.selection() if not replace_all else result_tree.get_children()
    if not selected_items:
        messagebox.showwarning("Thông báo", "Hãy chọn dòng cần thay thế")
        return
        
    keyword = keyword_var.get()
    replace_text = replace_var.get()
    
    for item in selected_items:
        values = result_tree.item(item)["values"]
        file_path = result_tree.item(item)["tags"][0]
        
        # Xử lý file Excel
        if values[2]:  # Có giá trị ở cột sheet
            try:
                df = pd.read_excel(file_path, sheet_name=values[2])
                cell_value = str(df.iloc[int(values[3])-1, df.columns.get_loc(values[4])])
                new_value = cell_value.replace(keyword, replace_text)
                df.iloc[int(values[3])-1, df.columns.get_loc(values[4])] = new_value
                df.to_excel(file_path, sheet_name=values[2], index=False)
                # Cập nhật giá trị trong tree
                values = list(values)
                values[5] = new_value
                result_tree.item(item, values=values)
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể thay thế trong file Excel: {str(e)}")
        else:  # File text
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    lines = f.readlines()
                
                line_num = int(values[3])
                lines[line_num-1] = lines[line_num-1].replace(keyword, replace_text)
                
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.writelines(lines)
                
                # Cập nhật giá trị trong tree
                values = list(values)
                values[5] = lines[line_num-1].strip()
                result_tree.item(item, values=values)
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể thay thế trong file text: {str(e)}")
    
    if replace_all:
        messagebox.showinfo("Thông báo", "Đã thay thế tất cả các kết quả")
    else:
        messagebox.showinfo("Thông báo", "Đã thay thế thành công")

# ---- Thiết lập giao diện ----
root = tk.Tk()

# --- Đặt AppID cho Windows (bắt buộc để taskbar hiển thị đúng icon) ---
if os.name == "nt":
    appid = "MyCompany.GrepTool.1.0"
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(appid)

# --- Tìm icon: có 2 trường hợp ---
if getattr(sys, 'frozen', False):
    # Đang chạy trong file .exe
    base_path = sys._MEIPASS  # thư mục tạm của PyInstaller
else:
    # Khi chạy .py
    base_path = os.path.dirname(__file__)

icon_path = os.path.join(base_path, "cheems.ico")
if os.path.exists(icon_path):
    root.iconbitmap(icon_path)

root.title("Grep Tool")
root.geometry("800x600")

# Thiết lập khung chính
root.rowconfigure(0, weight=1)
root.columnconfigure(0, weight=1)

frame = ttk.Frame(root, padding=10)
frame.grid(row=0, column=0, sticky="nsew")

# Cấu hình khung phụ
for i in range(3):   # 3 cột: nhãn, ô nhập liệu, nút
    frame.columnconfigure(i, weight=1)
frame.rowconfigure(4, weight=1)  # Dòng chứa bảng kết quả

# Folder
folder_frame = ttk.Frame(frame)
folder_frame.grid(row=0, column=0, columnspan=3, sticky="w", padx=60)

ttk.Label(frame, text="Folder:").grid(row=0, column=0, sticky="w")
folder_var = tk.StringVar()
folder_entry = ttk.Entry(folder_frame, textvariable=folder_var, justify='left', width=40)
folder_entry.pack(side="left")
ttk.Button(folder_frame, text="Browse", command=choose_folder).pack(side="left", padx=(2,0))

# Keyword (sửa lại layout)
ttk.Label(frame, text="Keyword:").grid(row=1, column=0, sticky="w")
keyword_var = tk.StringVar()
ttk.Entry(frame, textvariable=keyword_var).grid(row=1, column=0, sticky="w", padx=60)

# Replace section
ttk.Label(frame, text="Replace:").grid(row=1, column=1, sticky="w")
replace_var = tk.StringVar()
ttk.Entry(frame, textvariable=replace_var).grid(row=1, column=1, sticky="e", padx=10)

replace_frame = ttk.Frame(frame)
replace_frame.grid(row=2, column=1, sticky="e", padx=5)
ttk.Button(replace_frame, text="Replace", command=lambda: do_replace(False)).pack(side="left", padx=2)
ttk.Button(replace_frame, text="Replace All", command=lambda: do_replace(True)).pack(side="left", padx=2)

# Extension
ttk.Label(frame, text="Extension:").grid(row=2, column=0, sticky="w")
ext_var = tk.StringVar(value="*.*")
ttk.Entry(frame, textvariable=ext_var).grid(row=2, column=0, sticky="w", padx=60)
ttk.Label(frame, text="(vd: *.xlsx, *.csv, *.txt, *.*)").grid(row=2, column=0, sticky="w", padx=200)

# Search button - tạo biến để lưu trạng thái
search_in_progress = False
current_stop_event = None

def handle_search_button():
    global search_in_progress, current_stop_event
    if search_in_progress:
        # Nếu đang tìm kiếm, dừng lại
        if current_stop_event:
            current_stop_event.set()
        search_in_progress = False
    else:
        # Bắt đầu tìm kiếm mới
        grep_files()

search_button = ttk.Button(frame, text="Grep", command=handle_search_button)
search_button.grid(row=3, column=0, padx=5, sticky="w")

# Treeview
frame.rowconfigure(4, weight=1)

result_tree = ttk.Treeview(frame, columns=("stt", "file", "sheet", "row", "col", "content"), 
                          show="headings", selectmode="browse")

# Định nghĩa các cột
result_tree.heading("stt", text="No.")
result_tree.heading("file", text="File Name")
result_tree.heading("sheet", text="Sheet")
result_tree.heading("row", text="Row")
result_tree.heading("col", text="Column")
result_tree.heading("content", text="Content")

# Đặt độ rộng cột - ẩn cột Sheet và Column ban đầu
result_tree.column("stt", width=50, minwidth=30)  # Rộng hơn cho số thứ tự
result_tree.column("file", width=300, minwidth=150)  # Thu nhỏ lại để cân đối
result_tree.column("sheet", width=0, minwidth=0)  # Ẩn ban đầu
result_tree.column("row", width=50, minwidth=30)  # Rộng hơn cho số dòng
result_tree.column("col", width=0, minwidth=0)    # Ẩn ban đầu
result_tree.column("content", width=350, minwidth=200)  # Thu nhỏ lại để hiển thị đủ các cột

result_tree.grid(row=4, column=0, columnspan=3, sticky="nsew", pady=10)

# Thanh cuộn cho Treeview
scrollbar = ttk.Scrollbar(frame, orient="vertical", command=result_tree.yview)
scrollbar.grid(row=4, column=3, sticky="ns")
result_tree.configure(yscrollcommand=scrollbar.set)

# Gán sự kiện double-click
def on_tree_event(event):
    region = result_tree.identify_region(event.x, event.y)
    if region == "heading":
        # Xử lý double-click trên header để điều chỉnh cột
        column = result_tree.identify_column(event.x)
        column_name = result_tree.column(column, "id")
        
        # Tìm độ rộng lớn nhất của nội dung trong cột
        max_width = len(result_tree.heading(column_name)["text"]) * 10
        
        for item in result_tree.get_children():
            values = result_tree.item(item)["values"]
            col_index = result_tree.column(column_name, "id")[1:]
            try:
                text = str(values[int(col_index)])
                width = len(text) * 7
                if width > max_width:
                    max_width = width
            except:
                continue
        
        result_tree.column(column_name, width=max_width)
    else:
        # Xử lý double-click trên nội dung để mở file
        item = result_tree.selection()[0]
        file_path = result_tree.item(item)['tags'][0]
        open_file(file_path)

# Thay thế cả 2 binding cũ bằng một binding mới
result_tree.bind("<Double-1>", on_tree_event)

root.mainloop()