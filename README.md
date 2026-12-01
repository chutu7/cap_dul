# Tính độ giãn dài cáp dự ứng lực và kiểm tra căng kéo ngoài hiện trường

Hai phần, nối với nhau bằng một file dữ liệu:

```
 VĂN PHÒNG (tinh-toan/)                          HIỆN TRƯỜNG (hien-truong/)
 nhập tọa độ cáp, thông số ──► tính ──► gói dữ liệu .json ──► web: chọn bó, nhập số đo
 Excel kết quả, kiểm tra                          (gửi qua Zalo/email)      so với lý thuyết, báo ĐẠT/KHÔNG ĐẠT
```

- **`tinh-toan/`**: chương trình Python (giao diện Streamlit) tính độ giãn dài có xét ma sát, xuất Excel có công thức,
  kiểm tra bất thường, và tạo **gói dữ liệu hiện trường**.
- **`hien-truong/`**: web tĩnh (HTML/JS, không cần máy chủ) cài được lên điện thoại, chạy được khi mất sóng.
  Nạp gói dữ liệu, chọn bó, nhập ΔL đo từng cấp lực (và từng kích với bó căng 2 đầu), tự so với lý thuyết,
  kết luận ĐẠT khi trong khoảng dung sai (mặc định 95%–105%), lưu lịch sử, tải CSV, in.

## Dùng nhanh

**Văn phòng**
1. `tinh-toan/`: bấm đúp `chay_app.bat` (Windows) hoặc `pip install -r requirements.txt` rồi `streamlit run app.py`.
2. Tải file nhập liệu mẫu, điền bó cáp và tọa độ (mét), tải lên.
3. Ở thanh bên, mục "Công trình, kích và đồng hồ": nhập kích, đồng hồ và chỉ số MPa từng cấp lực.
4. Tải **Excel kết quả** (lưu hồ sơ) và **gói dữ liệu hiện trường (.json)**.

**Hiện trường**
1. Mở địa chỉ web của dự án (xem `docs/HUONG_DAN.md` để bật GitHub Pages), lần đầu cần có mạng.
2. "Nạp gói dữ liệu" chọn file `.json` nhận từ văn phòng. Gói được lưu trên máy, lần sau mở lại là có.
3. Chọn bó, nhập ΔL đo từng cấp lực, xem kết luận ngay. "Lưu kết quả" để giữ lịch sử, "Tải CSV" để gửi về.

Thử không cần số liệu thật: `tinh-toan/du-lieu-mau/` (số liệu giả lập) và nút "Dùng gói mẫu" trên web.

## BẢO MẬT, đọc trước khi đưa lên GitHub

- GitHub Pages miễn phí chỉ chạy từ **kho công khai**. Mã nguồn công khai là ổn, nhưng **không đưa số liệu thật** (tọa độ cáp,
  file Excel kết quả, gói `.json` của dự án) vào kho. `.gitignore` đã chặn các tên file thường gặp, hãy đặt số liệu thật trong `du-lieu-rieng/`.
- Gói dữ liệu **không nằm trên web**: người dùng tự nạp từ máy, web chỉ lưu trong trình duyệt của máy đó. Khi gửi gói qua Zalo hoặc email,
  coi nó là tài liệu của dự án.
- Trước khi `git push`, chạy `git status` và `git diff --stat` để chắc không có file số liệu thật.

## Cách tính (tóm tắt)

Lực tại điểm i: `P = P1 · e^-(k·x + μ·α)`, độ giãn dài đoạn `ΔL = Ptb · L / (Ap · Ep)`. Bó căng 2 đầu chia tại điểm cân bằng lực
(hoặc tim chiều dài). Tổng độ giãn dài khi căng = ΔL bó cáp + cáp trong kích + tụt nêm (mỗi kích một lần). Bảng căng kéo lý thuyết:
`ΔL cấp k = Tổng ΔL × (cấp k - cấp đầu)`, cấp đầu (thường 0,2Pk) là "số dây". Chi tiết trong sheet "Giải thích công thức" của file Excel kết quả.

## Giới hạn cần biết

- Số lý thuyết theo từng kích của bó căng 2 đầu tính cho căng **đồng thời**. Trình tự dẫn trước chỉ có số cuối cùng (sheet Kiểm tra, gói dữ liệu),
  chưa có số từng cấp lực.
- Kết quả kiểm tra tự động chỉ phát hiện số liệu phi lý hoặc mâu thuẫn nội bộ, không thay cho tính độc lập.
- Web hiện trường chưa đồng bộ nhiều máy với nhau: mỗi máy lưu riêng, gửi kết quả bằng CSV.
- Sau khi sửa web, tăng `PHIEN_BAN` trong `hien-truong/sw.js` để điện thoại nhận bản mới.

## Phát triển

```
cd tinh-toan && pip install -r requirements.txt pytest && python -m pytest -q
node hien-truong/tests/logic.test.js && node hien-truong/tests/app.smoke.test.js
```
`app.smoke.test.js` chạy `app.js` với DOM giả để bắt lỗi chạy, **không thay cho thử trên trình duyệt thật**.
