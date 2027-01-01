# Tổng hợp báo cáo PCGD

App Windows gộp các file danh sách đối tượng phổ cập giáo dục, kiểm tra dữ liệu, lọc theo phường/xã và soạn
biểu lấy xác nhận công an.

**Tải app:** [TongHopPCGD.exe](https://github.com/quangnv1097/tong-hop-pcgd/releases/latest/download/TongHopPCGD.exe)
(Windows 10 hoặc 11, 64-bit, không cần cài gì). App chạy trên máy người dùng và không gửi dữ liệu trẻ đi đâu.
Cách dùng: xem [HUONG_DAN.txt](HUONG_DAN.txt).

## Ra bản mới

1. Sửa mã, tăng `PHIEN_BAN` trong `app.py`, thêm mục cùng số vào `THAY_DOI.md`.
2. Đẩy lên nhánh `main`, chờ GitHub Actions báo xanh.
3. Mở [Actions, mục Đóng gói](https://github.com/quangnv1097/tong-hop-pcgd/actions/workflows/dong-goi.yml),
   bấm **Run workflow**.

GitHub tự đóng gói trên Windows, chạy thử rồi phát hành. App của khách sẽ hiện nút "Có bản mới".

Không đưa file Excel có dữ liệu thật lên kho này. Kiểm thử dùng dữ liệu giả do `tests/tao_mau.py` tạo ra.

| File | Nội dung |
|---|---|
| `app.py` | Giao diện |
| `tonghop.py` | Đọc file, kiểm tra và sửa theo logic, xuất Excel |
| `capnhat.py` | Cập nhật từ GitHub Releases |
| `dong_goi.py` | Đóng gói file .exe |
