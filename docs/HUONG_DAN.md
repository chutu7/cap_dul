# Hướng dẫn đưa lên GitHub và dùng

## 1. Tạo kho trên GitHub
1. Đăng nhập GitHub, bấm **New repository**, đặt tên (ví dụ `cap-dul`), chọn **Public** (cần để dùng GitHub Pages miễn phí), không tick tạo README.
2. Trên máy, giải nén gói, mở terminal trong thư mục `cap-dul` và chạy:

```
git init -b main
git add .
git status
git commit -m "Khởi tạo dự án"
git remote add origin https://github.com/<tên-của-bạn>/cap-dul.git
git push -u origin main
```
Chạy `git status` trước khi commit và kiểm tra **không có** file số liệu thật. Nếu không quen git, dùng GitHub Desktop (kéo thư mục vào, Commit, Publish).

## 2. Bật web hiện trường (GitHub Pages)
1. Vào kho → **Settings** → **Pages** → mục **Source** chọn **GitHub Actions**.
2. Mỗi lần đẩy thay đổi vào `hien-truong/`, workflow "Đưa web hiện trường lên GitHub Pages" tự chạy (xem tab **Actions**).
3. Địa chỉ web: `https://<tên-của-bạn>.github.io/cap-dul/`.

## 3. Cài web lên điện thoại
Mở địa chỉ trên Chrome (Android) hoặc Safari (iPhone) khi có mạng, rồi **Thêm vào màn hình chính**. Từ lần sau mở được khi mất sóng.
Bấm "Dùng gói mẫu" để thử, sau đó "Nạp gói dữ liệu" bằng file thật.

## 4. Quy trình mỗi dự án
1. Văn phòng chạy chương trình tính, nhập kích và đồng hồ, tải **Excel kết quả** và **goi_hien_truong.json**.
2. Gửi file `.json` cho người ở hiện trường (Zalo, email). Không đưa file này vào kho GitHub.
3. Hiện trường nạp gói, nhập số đo, lưu và tải CSV gửi về văn phòng để lưu hồ sơ.

## 5. Khi sửa web
Sửa trong `hien-truong/`, tăng `PHIEN_BAN` trong `sw.js` (ví dụ `capdul-v2`), commit và push. Điện thoại nhận bản mới ở lần mở sau khi có mạng.
