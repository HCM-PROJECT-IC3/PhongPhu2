# Tin học Nhí – Hướng dẫn cho thầy cô

## Cập nhật danh sách học sinh (mỗi đầu năm / khi có học sinh chuyển lớp)

1. Mở **nhap-du-lieu.html** (trang thầy cô).
2. **Bước 1:** kéo thả các tệp Excel danh sách lớp (xuất từ phần mềm quản lí trường) vào ô.
   Trang chỉ đọc cột *Họ tên*, tự bỏ học sinh "Chuyển đi". Xem bảng xem trước: lớp **mới** / **thay** / **giữ**.
3. **Bước 2:** nhập mật khẩu, bấm **Cập nhật danh sách học sinh**.
   Apps Script ghi sheet *HocSinh* và tự đồng bộ sang Firebase. Học sinh tải lại trang là thấy lớp mới.

> Tệp Excel gốc có mã định danh, ngày sinh, số điện thoại: **không** đưa lên git hay mạng
> (thư mục `DS lop/` và mọi tệp `.xlsx` đã nằm trong `.gitignore`).

Muốn cập nhật cả tệp `de-hk1.js` (danh sách dự phòng khi mất mạng):

```
pip install openpyxl
python tools/build_de_hk1.py "DS lop"
```

## Cài đặt một lần (khi đổi Code.gs hoặc firestore.rules)

**Apps Script** (Google Sheet → Tiện ích mở rộng → Apps Script):
1. Dán toàn bộ `Code.gs`.
2. Cài đặt dự án (bánh răng) → bật *Hiển thị tệp kê khai "appsscript.json"* → dán nội dung `appsscript.json`.
3. Chạy hàm `caiMatKhau()` một lần (đổi mật khẩu trong hàm trước) → cho phép các quyền được hỏi.
4. Triển khai → Quản lý bản triển khai → bút chì → Phiên bản: **Mới** → Triển khai (giữ nguyên URL /exec).
5. Tài khoản Google chạy Apps Script phải là chủ (Owner/Editor) của dự án Firebase `datapp2` thì mới tự đồng bộ được.

**Firebase** (Console → Firestore → Rules): dán `firestore.rules` → Publish.

Sửa tay sheet *HocSinh*? Chạy hàm `dongBoFirebase()` trong trình soạn Apps Script để đẩy sang Firebase.

## Học sinh làm bài

- Chọn khối → lớp → tên, rồi chọn **Bài trắc nghiệm** hoặc **Bài thực hành** (Làm bài / Ôn tập).
- Bài đang làm được **tự lưu trên máy**: lỡ tải lại trang, em bấm lại *Làm bài* → *Làm tiếp*. Đồng hồ vẫn chạy.
- Bài thực hành: tệp đính kèm lưu vào Google Drive, thư mục *Tin học Nhí - Bài thực hành / Lớp …*; chữ em gõ ghi vào sheet *ThucHanh*.
