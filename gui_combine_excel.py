#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GUI đơn giản để chọn folder chứa các file ZIP và gọi hàm process_zip_files
trong combine_excel.py, sau đó dùng PyInstaller để đóng gói thành .exe cho Windows.

Nâng cấp:
- Nút chạy được style lại dễ nhìn hơn.
- Hiển thị log xử lý ngay trong cửa sổ GUI.
- Cho phép người dùng chọn thư mục lưu file kết quả.
"""

import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
from pathlib import Path

from combine_excel import process_zip_files


class _LogRedirector:
    """Đối tượng dùng để redirect stdout/stderr vào ô log trong GUI."""

    def __init__(self, write_callback, original_stream):
        self._write_callback = write_callback
        self._original_stream = original_stream

    def write(self, message: str):
        if message:
            self._write_callback(message)
        if self._original_stream:
            self._original_stream.write(message)

    def flush(self):
        if self._original_stream and hasattr(self._original_stream, "flush"):
            self._original_stream.flush()


def run_process(
    input_folder_str: str,
    output_name_str: str,
    output_dir_str: str,
    status_label: tk.Label,
    run_button: tk.Button,
    append_log,
):
    """Chạy process_zip_files trong thread riêng để không làm treo GUI."""
    try:
        input_folder = Path(input_folder_str).resolve()
        if not input_folder.exists() or not input_folder.is_dir():
            messagebox.showerror("Lỗi", f"Folder không hợp lệ:\n{input_folder}")
            status_label.config(text="Folder không hợp lệ", fg="red")
            return

        if not output_name_str.strip():
            output_name_str = "combined_data.xlsx"

        # Nếu người dùng chọn thư mục lưu kết quả, tạo đường dẫn tuyệt đối
        if output_dir_str.strip():
            output_path = Path(output_dir_str).expanduser().resolve() / output_name_str
            output_arg = str(output_path)
        else:
            # Giữ hành vi cũ: lưu ngang cấp với folder đầu vào
            output_arg = output_name_str

        # Khóa nút trong khi đang chạy
        run_button.config(state=tk.DISABLED)
        status_label.config(text="Đang xử lý, vui lòng đợi...", fg="black")

        # Redirect log ra ô log
        original_stdout = sys.stdout
        original_stderr = sys.stderr
        sys.stdout = _LogRedirector(append_log, original_stdout)
        sys.stderr = _LogRedirector(append_log, original_stderr)

        try:
            append_log("\n=== BẮT ĐẦU XỬ LÝ ===\n")
            # Gọi hàm gốc
            process_zip_files(input_folder, output_arg)
            append_log("\n=== HOÀN THÀNH XỬ LÝ ===\n")

            messagebox.showinfo("Hoàn thành", "Đã gộp file xong!")
            status_label.config(text="Hoàn thành!", fg="green")
        finally:
            # Khôi phục stdout/stderr
            sys.stdout = original_stdout
            sys.stderr = original_stderr
    except Exception as e:
        append_log(f"\n[LỖI] {e}\n")
        messagebox.showerror("Lỗi", f"Có lỗi xảy ra:\n{e}")
        status_label.config(text="Có lỗi xảy ra", fg="red")
    finally:
        run_button.config(state=tk.NORMAL)


def main():
    root = tk.Tk()
    root.title("Gộp Excel trong ZIP")

    # Biến lưu đường dẫn / tên file
    input_folder_var = tk.StringVar()
    output_name_var = tk.StringVar(value="combined_data.xlsx")
    output_dir_var = tk.StringVar()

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

    # Row 3: chọn thư mục lưu kết quả (tuỳ chọn)
    tk.Label(root, text="Thư mục lưu file kết quả (tuỳ chọn):").grid(
        row=2, column=0, sticky="w", padx=5, pady=5
    )
    entry_output_dir = tk.Entry(root, textvariable=output_dir_var, width=50)
    entry_output_dir.grid(row=2, column=1, padx=5, pady=5)

    def browse_output_dir():
        folder = filedialog.askdirectory(title="Chọn thư mục lưu file kết quả")
        if folder:
            output_dir_var.set(folder)

    tk.Button(root, text="Chọn...", command=browse_output_dir).grid(
        row=2, column=2, padx=5, pady=5
    )

    # Row 4: nút chạy
    def append_log_from_thread(message: str):
        """Append log từ thread background một cách an toàn."""
        def _append():
            log_text.config(state="normal")
            log_text.insert(tk.END, message)
            log_text.see(tk.END)
            log_text.config(state="disabled")

        root.after(0, _append)

    def on_run():
        in_folder = input_folder_var.get().strip()
        out_name = output_name_var.get().strip()
        out_dir = output_dir_var.get().strip()
        if not in_folder:
            messagebox.showwarning(
                "Thiếu thông tin", "Vui lòng chọn thư mục chứa các file ZIP."
            )
            return

        # Chạy trong thread riêng để GUI không bị đơ
        t = threading.Thread(
            target=run_process,
            args=(in_folder, out_name, out_dir, status_label, run_button, append_log_from_thread),
            daemon=True,
        )
        t.start()

    run_button = tk.Button(
        root,
        text="Bắt đầu gộp",
        command=on_run,
        bg="#0d6efd",
        fg="white",
        activebackground="#0b5ed7",
        activeforeground="white",
        padx=10,
        pady=5,
    )
    run_button.grid(row=3, column=0, columnspan=3, pady=10)

    # Row 5: ô log
    tk.Label(root, text="Nhật ký xử lý:").grid(
        row=4, column=0, sticky="w", padx=5, pady=(5, 0)
    )
    log_text = ScrolledText(root, width=70, height=15, state="disabled")
    log_text.grid(row=5, column=0, columnspan=3, padx=5, pady=(0, 5))

    # Row 6: trạng thái ngắn gọn
    status_label = tk.Label(root, text="", fg="black")
    status_label.grid(row=6, column=0, columnspan=3, padx=5, pady=5, sticky="w")

    # Hiển thị hướng dẫn ngắn gọn khi mở ứng dụng
    def show_help():
        messagebox.showinfo(
            "Hướng dẫn nhanh",
            (
                "- Tool chỉ gộp dữ liệu từ dòng 7 trở đi của mỗi file Excel.\n"
                "- File đầu tiên trong một nhóm giữ nguyên dòng 1-6 (header).\n"
                "- Nếu nội dung dòng 3 khác nhau giữa các file, mỗi nội dung sẽ tạo thành một sheet riêng."
            ),
        )

    root.after(200, show_help)

    root.resizable(False, False)
    root.mainloop()


if __name__ == "__main__":
    main()


