# Tool sinh packing label 4x6 inch

Tool đọc mỗi dòng trong file Excel và tạo một trang PDF khổ dọc 4x6 inch. Mỗi trang mặc định chứa 4 block SKU/Quantity giống nhau, có barcode thật và khung viền đen.

## Cài đặt

Yêu cầu Python 3.10 trở lên:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

Trên macOS/Linux, dùng `source .venv/bin/activate` thay cho lệnh kích hoạt PowerShell.

## Chạy

```powershell
python generate_labels.py input.xlsx output.pdf
```

Hoặc chạy giao diện web local:

```powershell
python web_app.py
```

Sau đó mở `http://127.0.0.1:8501` để upload Excel, xem trước và tải PDF.

## Deploy lên Vercel

Repository đã khai báo Flask entrypoint trong `pyproject.toml`. Khi import vào Vercel:

- Application Preset: `Flask`
- Root Directory: `./`
- Build Command, Output Directory và Install Command: để mặc định

Web app tạo PDF trong thư mục tạm của Vercel Function và trả file ngay trong cùng request, không cần database hay persistent storage.

Ví dụ với file mẫu đi kèm:

```powershell
python generate_labels.py outputs\packing_label_tool\sample_input.xlsx output\pdf\sample_labels.pdf
```

Tùy chọn:

```text
--sheet "Labels"          Chọn worksheet; mặc định là sheet đầu tiên
--labels-per-sheet 4      Số block lặp lại trên một tem/trang
--show-size-footer        Hiện dòng "Size: 4x6 in" ở cuối trang
--log-level DEBUG         Mức log: DEBUG/INFO/WARNING/ERROR
```

## Cột Excel

Tên chuẩn: `From_Company`, `From_Address`, `PO_No`, `PKG_ID`, `SKU_No`, `SKU_Barcode`, `Quantity`.

- `From_Address` có thể chứa nhiều dòng trong một ô. Tool cũng tự ghép các cột `From_Address_1`, `From_Address_2`, ... theo thứ tự.
- Có thể bổ sung tên cột thực tế vào biến `COLUMN_ALIASES` ở đầu `generate_labels.py`.
- Với các mã có số 0 ở đầu, hãy định dạng ô Excel là **Text** để Excel không làm mất số 0.
- `SKU_Barcode` gồm 12 chữ số sẽ được tính check digit; 13 chữ số phải có checksum đúng. Trường hợp khác được chuyển sang Code128 và ghi cảnh báo.
- `PKG_ID` và `Quantity` luôn dùng Code128.

## In đúng kích thước

Chọn khổ giấy 4x6 inch, hướng dọc, tỷ lệ **Actual size / 100%**. Tắt các lựa chọn “Fit to page” hoặc tự co giãn của trình in. Nên test scan một trang trước khi in hàng loạt.
