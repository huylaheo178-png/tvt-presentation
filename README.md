# Trình Chiếu Hội Nghị (TVT)

Ứng dụng Windows để điều khiển trình chiếu, chuẩn bị kịch bản và quản lý nội dung sự kiện tại máy; không phải sản phẩm đại diện chính thức cho cơ quan, tổ chức nào.

## Cài và chạy

1. Tải gói Windows từ mục Releases khi đã có bản ổn định. Giải nén vào thư mục có quyền ghi riêng.
2. Mở tệp EXE để sử dụng. Tệp PowerPoint, ảnh, video và âm thanh do người dùng tự chuẩn bị; không có tài liệu hội nghị hoặc nhạc trong gói.
3. Khi cài lên bản cũ, chỉ thay tệp ứng dụng lúc đã thoát; giữ nguyên `Du-lieu`, `media`, shortcut và các cấu hình cục bộ.
4. Cập nhật là tùy chọn, được xác minh chữ ký. Ứng dụng chỉ áp dụng bản cập nhật ở lần mở tiếp theo, không trong phiên chiếu. Khi mất mạng, vẫn mở phiên bản hiện tại.

## Mã nguồn

Windows 64-bit, Python 3.13, PyInstaller (để đóng gói). Chạy `python HoiNghi.pyw` từ thư mục mã nguồn. Chạy `python -I -S -B test_v45.py` để kiểm thử cập nhật độc lập. Hướng dẫn đóng gói, ký và phát hành trong [PHAT-HANH.md](PHAT-HANH.md).

Chỉ dùng nội dung đa phương tiện có quyền sử dụng. Tệp cấu hình dữ liệu, nội dung sự kiện, nhạc và khóa ký riêng phải ở ngoài kho.
