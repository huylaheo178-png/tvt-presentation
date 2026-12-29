# Hội nghị V4.5 – cập nhật trên Windows

## Trên máy trình chiếu

- Lần đầu, nhận V4.5 từ người quản trị qua kênh tin cậy, đối chiếu SHA-256 riêng. Khi đã thoát V4.4, chỉ đặt `HoiNghi.exe`, `MO TRINH CHIEU.html` và `version.json` vào thư mục ứng dụng có quyền ghi. Giữ nguyên đường dẫn EXE của lối tắt. Giữ `Du-lieu`, `media`, kịch bản, danh sách, cấu hình và mọi tệp khác tại chỗ.
- Vào **Chương trình → Thông tin → Tự cập nhật khi mở ứng dụng**. Mặc định tắt, riêng từng bản cài. Bật để kiểm tra ngay và mỗi lần mở. Tắt để hủy bản đang chờ. Khi mất mạng, tiếp tục dùng bản hiện tại.
- Khi phát hoặc chiếu, tác vụ tải dừng đến hết phiên. Khi đã tải và xác minh xong, lưu công việc, dừng phát, đóng màn chiếu, chọn **Thoát ứng dụng**, rồi mở lại bằng lối tắt cũ. Chỉ đóng thẻ trình duyệt có thể vẫn để máy chủ chạy. Mở lối tắt lần nữa khi đang chạy sẽ không cài bản mới.
- Không chạy EXE trong `.hoinghi` trực tiếp. Thư mục này chứa khóa phiên, trạng thái và các bản ứng dụng đặt song song. Dùng thư mục cá nhân, tránh cho người khác ghi vào bản cài. Không cần quyền quản trị.

## Tạo bản phát hành (máy ký riêng)

Windows x64, Python 3.13 và PyInstaller 6.11.1 trở lên đã được phê duyệt trong cùng môi trường. Dùng nguồn ứng dụng sạch. Các lệnh PowerShell dưới đây chạy từ thư mục mã nguồn; thay `python` bằng trình thông dịch của môi trường đó nếu cần.

1. Chỉ khi được phép khởi tạo khóa chính thức, chạy `python release.py init-key --key-file "<THU_MUC_KY_RIENG>/production.private"` **một lần**. Lưu dấu vân tay khóa công khai. Bảo vệ và sao lưu ngoại tuyến `<THU_MUC_KY_RIENG>/production.private (nằm ngoài thư mục mã nguồn; thay bằng đường dẫn riêng, không đồng bộ)` (khóa RSA-3072 dạng BLOB chưa mã hóa, chỉ tài khoản ký được đọc). Lệnh từ chối ghi đè. Không đưa khóa vào Git, thư mục phân phối hay máy trình chiếu.
2. Dùng cùng khóa và cùng nguồn cho tất cả máy, kể cả bản V4.5 đầu tiên. Thay `{OWNER}` và `{REPO}` khi đã có kho GitHub Releases đọc được công khai. Chưa có kho thì dừng trước bước dựng. Mỗi bản sửa phải tăng phiên bản, kể cả sau khi thu hồi bản lỗi.

   ```powershell
   $url = 'https://github.com/{OWNER}/{REPO}/releases/latest/download/manifest.json'
   python release.py version 4.5
   python release.py build-sign --manifest-url $url --key-file "<THU_MUC_KY_RIENG>/production.private"
   ```

   Lệnh `version` sửa nhãn HTML và `version.json`. `build-sign` dùng `HoiNghi.spec` tạo EXE một tệp, kèm HTML dự phòng, phiên bản, URL và khóa **công khai**. Sau khi ký và giải nén kiểm tra, `dist/v4.5/` chứa ba tệp cập nhật và một ZIP cài lần đầu (bootstrap): `HoiNghi-v4.5.zip`, `manifest.json`, `version.json`. Không ghi đè thư mục phát hành cũ. ZIP chỉ có ba tệp ở mục đầu; các mô-đun Python nằm trong EXE.
3. Kiểm tra lại trên hai thư mục thử riêng, gồm khởi động EXE, mở giao diện, nâng cấp và khôi phục. **Chỉ sau khi được phép**, tạo bản nháp GitHub Release thủ công với tag `v4.5`, đính kèm ba tệp cập nhật trong `dist/v4.5/` (có thể đính kèm thêm ZIP bootstrap để cài lần đầu). Đối chiếu SHA-256. Khi được duyệt phát hành, chọn bản ổn định mới nhất. Không có bước tự đẩy lên mạng. URL gói phải là `https://github.com/{OWNER}/{REPO}/releases/download/v{VERSION}/HoiNghi-v{VERSION}.zip`.

## Kiểm tra và khôi phục

- `python -I -S -B test_v45.py` chạy bộ thử Windows với hai bản cài giả, máy chủ loopback, khóa tạm trong RAM và tiến trình Python thay thế EXE. Không cần PyInstaller. Trình duyệt và phép dò âm thanh hệ thống được thay thế trong bộ thử.
- `python local_fixture.py --version 4.6` chạy nguồn thử độc lập tại `http://127.0.0.1:{PORT}/releases/latest/download/manifest.json`. Trong **bản sao mã nguồn thử riêng**, lưu dòng JSON in ra vào `.hoinghi-dev/dev.json` (UTF-8), chạy `python HoiNghi.pyw --update-dev` và bật cập nhật. Khóa đổi mỗi lần chạy nguồn thử. EXE mẫu chỉ là dữ liệu giả để thử tải và quay lại bản gốc; bộ thử tự động kiểm tra cả nâng cấp thành công. Bản đóng gói luôn bỏ qua chế độ này.
- `manifest.schema.json` mô tả định dạng. Bỏ trường `signature`, sắp xếp khóa đệ quy, dùng JSON ASCII không khoảng trắng (`sort_keys=True, ensure_ascii=True, separators=(',', ':')`), không xuống dòng. Ký RSA PKCS#1 v1.5/SHA-256, chữ ký Base64. Giới hạn manifest 16 KiB; gói ZIP dạng lưu nguyên, có kích thước và SHA-256 cho cả gói lẫn từng tệp. Chỉ chấp nhận chuyển hướng GitHub đúng kho/tag hoặc liên kết tài sản tạm do GitHub trả về trên `release-assets.githubusercontent.com`.
- EXE gốc giữ khóa chạy, xác minh lại bản chờ trước khi mở giao diện. Tiến trình mới có 45 giây để kiểm tra phiên bản, nguồn, khóa, HTML và khả năng gắn cổng. Trình khởi chạy chuyển `state.json` nguyên tử rồi cho phép phục vụ. Nếu kiểm tra thất bại hoặc tiến trình thoát lỗi trong 30 giây đầu, ứng dụng thử bản tốt trước đó, sau cùng là V4.5 gốc. Bản đã lỗi bị chặn theo số phiên bản. Khi mất khóa, đổi nguồn, hoặc cần thay chính trình khởi chạy gốc, phân phối lại thủ công qua kênh tin cậy.

## ZIP cài lần đầu và cấu hình cục bộ

- Dùng `Trinh-Chieu-TVT-v4.5-bootstrap.zip` ở lượt đầu để giữ nguyên tên `Trình Chiếu MTTQ.exe` (tên tương thích lối tắt cũ). Chỉ chép ba tệp ứng dụng sau khi thoát phiên, sao lưu EXE cũ; không ghi đè `Du-lieu`, `media` hoặc shortcut.
- Nếu có ánh xạ phông đặc thù riêng theo deck, đặt `backdrop-local.json` cạnh EXE, chứa `{"drum_deck":"<sha256 64 chữ thường>"}`. Không chia sẻ tệp ánh xạ này trong GitHub Release hoặc ZIP; các bản cập nhật không thay đổi nó.
- Chưa có kho phát hành được duyệt: bản thử V4.5 offline không bật nguồn cập nhật. Đợi URL GitHub chính xác để tạo ZIP + manifest đã ký chính thức.

## An toàn khi dùng GitHub Releases

- Chưa có URL kho được duyệt, chưa tạo kho hay tải tệp nào. Chỉ dùng kho mã nguồn công khai đã được làm sạch, không chứa lịch sử riêng hay dữ liệu hội nghị; các tag phải trỏ tới snapshot đã rà soát. GitHub tự tạo source ZIP/tarball theo tag: trước khi tạo bản nháp, rà cả cây thư mục và lịch sử Git để chắc chắn không có dữ liệu hội nghị, nhạc, tài liệu, khóa, log, hay ánh xạ cục bộ. Không đẩy kho mã làm việc hoặc lịch sử riêng lên kho phát hành công khai.
- Bản nháp và prerelease không được cập nhật qua `/releases/latest`; kiểm tra đầy đủ bằng nguồn loopback trước. Sau khi người quản lý duyệt kho, tag và nội dung, chỉ tạo bản nháp để duyệt, sau đó mới phát hành ổn định nếu người quản lý đồng ý. Dùng một máy/copy thử độc lập xác nhận nhận được bản mới từ nguồn thật rồi mới hướng dẫn các máy hội trường cập nhật. Không đưa khóa truy cập GitHub hoặc mã riêng vào app khách.
## Nhạc và sự kiện tại máy

Tùy chọn: đặt tệp nhạc có quyền sử dụng vào thư mục `media`, đặt `default-media-local.json` cạnh EXE với nội dung ví dụ `{"waiting":"waiting.m4a","flowers":"flowers.mp3"}`. Nếu dùng bản cài cũ, có thể ánh xạ chính tên tệp đang có; không cần đổi tên, không xóa tệp. Không đưa ánh xạ, tệp nhạc, kế hoạch hội nghị, tài liệu hoặc ảnh lên kho.
