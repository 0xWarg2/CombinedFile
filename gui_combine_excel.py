#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GUI đơn giản để chọn folder chứa các file ZIP và gọi hàm process_zip_files
trong combine_excel.py, sau đó dùng PyInstaller để đóng gói thành .exe cho Windows.
"""

import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path

from combine_excel import process_zip_files


def run_process(input_folder_str, output_name_str, status_label, run_button):
    """Chạy process_zip_files trong thread riêng để không làm treo GUI."""
    try:
        input_folder = Path(input_folder_str).resolve()
        if not input_folder.exists() or not input_folder.is_dir():
            messagebox.showerror("Lỗi", f"Folder không hợp lệ:\n{input_folder}")
            status_label.config(text="Folder không hợp lệ")
            return

        if not output_name_str.strip():
            output_name_str = "combined_data.xlsx"

        # Khóa nút trong khi đang chạy
        run_button.config(state=tk.DISABLED)
        status_label.config(text="Đang xử lý, vui lòng đợi...")

        # Gọi hàm gốc
        process_zip_files(input_folder, output_name_str)

        messagebox.showinfo("Hoàn thành", "Đã gộp file xong!")
        status_label.config(text="Hoàn thành!")
    except Exception as e:
        messagebox.showerror("Lỗi", f"Có lỗi xảy ra:\n{e}")
        status_label.config(text="Có lỗi xảy ra")
    finally:
        run_button.config(state=tk.NORMAL)


def main():
    root = tk.Tk()
    root.title("Gộp Excel trong ZIP")

    # Biến lưu đường dẫn / tên file
    input_folder_var = tk.StringVar()
    output_name_var = tk.StringVar(value="combined_data.xlsx")

    # Row 1: chọn thư mục ZIP
    tk.Label(root, text="Thư mục chứa các file ZIP:").grid(
        row=0, column=0, sticky="w", padx=5, pady=5
    )
    entry_input = tk.Entry(root, textvariable=input_folder_var, width=50)
    entry_input.grid(row=0, column=1, padx=5, pady=5)

    def browse_input():
        folder = filedialog.askdirectory(title="Chọn thư mục chứa các file ZIP")
        if folder:
            input_folder_var.set(folder)

    tk.Button(root, text="Chọn...", command=browse_input).grid(
        row=0, column=2, padx=5, pady=5
    )

    # Row 2: tên file output
    tk.Label(root, text="Tên file xuất (.xlsx):").grid(
        row=1, column=0, sticky="w", padx=5, pady=5
    )
    entry_output = tk.Entry(root, textvariable=output_name_var, width=50)
    entry_output.grid(row=1, column=1, padx=5, pady=5)

    # Row 3: nút chạy + trạng thái
    status_label = tk.Label(root, text="", fg="blue")
    status_label.grid(row=3, column=0, columnspan=3, padx=5, pady=5, sticky="w")

    def on_run():
        in_folder = input_folder_var.get().strip()
        out_name = output_name_var.get().strip()
        if not in_folder:
            messagebox.showwarning(
                "Thiếu thông tin", "Vui lòng chọn thư mục chứa các file ZIP."
            )
            return

        # Chạy trong thread riêng để GUI không bị đơ
        t = threading.Thread(
            target=run_process,
            args=(in_folder, out_name, status_label, run_button),
            daemon=True,
        )
        t.start()

    run_button = tk.Button(root, text="Bắt đầu gộp", command=on_run)
    run_button.grid(row=2, column=0, columnspan=3, pady=10)

    root.resizable(False, False)
    root.mainloop()


if __name__ == "__main__":
    main()


