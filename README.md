# Combine Excel Files from ZIP Archives

Script Python để gộp tất cả file Excel từ các file ZIP trong một folder.

## Cài đặt

### 1. Tạo virtual environment (venv)

```bash
python3 -m venv venv
```

### 2. Kích hoạt virtual environment

**Trên macOS/Linux:**
```bash
source venv/bin/activate
```

**Trên Windows:**
```bash
venv\Scripts\activate
```

### 3. Cài đặt dependencies

```bash
pip install -r requirements.txt
```

## Sử dụng (chạy bằng Python)

### Cú pháp cơ bản

```bash
python combine_excel.py <đường_dẫn_folder_đầu_vào>
```

### Ví dụ

**Sử dụng tên file mặc định (`combined_data.xlsx`):**
```bash
python combine_excel.py "Đầu vào"
```

**Tùy chỉnh tên file đầu ra:**
```bash
python combine_excel.py "Đầu vào" --output "ket_qua.xlsx"
```

hoặc

```bash
python combine_excel.py "Đầu vào" -o "ket_qua"
```

## Sử dụng cho người dùng Windows (file `.exe` có GUI)

Nếu bạn là người dùng Windows cuối cùng, bạn **không cần cài Python**. Thay vào đó:

1. Nhà phát triển sẽ build sẵn file `gui_combine_excel.exe` bằng GitHub Actions.
2. Bạn chỉ cần tải file `gui_combine_excel.exe` này về máy và double‑click để chạy.

### Cách dùng GUI

- Mở `gui_combine_excel.exe` (double‑click).
- Ở dòng **“Thư mục chứa các file ZIP”**:
  - Bấm nút **“Chọn...”** và chọn folder chứa các file `.zip` cần gộp.
- Ở dòng **“Tên file xuất (.xlsx)”**:
  - Nhập tên file Excel đầu ra (ví dụ: `ket_qua.xlsx`), hoặc giữ nguyên mặc định `combined_data.xlsx`.
- Bấm nút **“Bắt đầu gộp”** và chờ tới khi hiện thông báo **“Đã gộp file xong!”**.

File Excel kết quả sẽ được tạo **ngang hàng với folder đầu vào** (giống logic của script gốc).

## Build file `.exe` bằng GitHub Actions (dành cho developer)

- Đảm bảo code đã được đẩy lên GitHub, ví dụ repo `xuanhaj/CombineExcelFile`.
- Trong repo đã có workflow tại `.github/workflows/build-exe.yml` với nội dung:
  - Chạy trên runner `windows-latest`.
  - Cài dependencies từ `requirements.txt` và cài `pyinstaller`.
  - Build bằng lệnh:
    - `pyinstaller --onefile --noconsole gui_combine_excel.py`
  - Upload file `dist/gui_combine_excel.exe` làm artifact.

### Lấy file `.exe` từ GitHub Actions

1. Push code lên nhánh `main` (hoặc chạy tay workflow qua tab **Actions** → **Run workflow**).
2. Vào tab **Actions** trong repo trên GitHub.
3. Chọn workflow run mới nhất của **“Build Windows GUI EXE”**.
4. Kéo xuống phần **Artifacts** và tải artifact `combine-excel-gui-exe`.
5. Giải nén nếu cần và lấy file `gui_combine_excel.exe` để phân phối cho người dùng Windows.

## Chức năng

- Quét tất cả file ZIP trong folder đầu vào
- Giải nén từng file ZIP
- Tìm tất cả file Excel (.xlsx, .xls) trong mỗi ZIP
- Gộp dữ liệu với logic đặc biệt:
  - File đầu tiên: Giữ nguyên dòng 1-6 (header)
  - File thứ 2 trở đi: Chỉ lấy dữ liệu từ dòng 7 trở đi
  - Cập nhật dòng 4 với thời gian sớm nhất - muộn nhất từ tất cả file
- Lưu file đầu ra ngang cấp với folder đầu vào

## Lưu ý

- Script sẽ cảnh báo nếu header (dòng 1-3, 5-6) khác nhau giữa các file
- Định dạng thời gian ở dòng 4: `dd/mm/yyyy`
- File đầu ra sẽ tự động thêm extension `.xlsx` nếu chưa có
- Cột STT (nếu có) sẽ được đánh số lại tự động

## Thoát virtual environment

Khi hoàn thành, bạn có thể thoát virtual environment bằng lệnh:

```bash
deactivate
```















