# Tra đường thư

Trang web nhỏ dùng trên điện thoại để tra **đường thư** sau khi sáp nhập tỉnh (2025):

- **Xã/phường mới** → đường thư đi theo **tỉnh cũ** trước sáp nhập (ví dụ: P. An Lộc, Đồng Nai → **Bình Phước**).
- **Cơ quan trung ương** → **900** hoặc **901**.
- **Cơ quan nội tỉnh Cần Thơ** → tuyến nội tỉnh (BCP, Bình Thủy, Cái Răng, Trà Nóc…).
- **Mã bưu gửi MD…VN** đã có trong danh sách.

Có thể gõ không dấu, viết tắt (bca, qk9, tw, hcm), phân biệt **xã** và **phường** trùng tên, và hỏi bằng giọng nói (nút micro, chạy tốt nhất trên Chrome Android).

## Dùng

Mở `index.html` bằng trình duyệt. Toàn bộ dữ liệu nằm sẵn trong file, không cần mạng (trừ phần nhận giọng nói).

## Đưa ra màn hình chính (dùng như app)

Trên iPhone: mở link bằng **Safari** → nút **Chia sẻ** → **Thêm vào MH chính** → **Thêm**. Biểu tượng "Đường thư" hiện trên màn hình chính, bấm vào là mở toàn màn hình.

Trên Android (Chrome): menu **⋮** → **Thêm vào màn hình chính**.

## Cập nhật dữ liệu khi quy tắc thay đổi

1. Sửa file Excel (giữ nguyên thứ tự và cấu trúc các sheet).
2. Mở PowerShell trong thư mục `tools` và chạy:

   ```powershell
   .\build.ps1 -Excel "C:\đường\dẫn\file.xlsx"
   ```

3. `index.html` được tạo lại; đưa file mới lên.

File Excel gốc **không** được đưa lên đây.

## Cấu trúc

- `index.html` — app hoàn chỉnh (giao diện + dữ liệu).
- `tools/src.html` — mã nguồn giao diện, dữ liệu được chèn vào chỗ `/*DATA*/`.
- `tools/build.ps1` — chạy toàn bộ quy trình: đọc Excel → trích dữ liệu → tạo `index.html`.
- `tools/dump.ps1`, `tools/extract.ps1`, `tools/compact.ps1` — các bước con.
