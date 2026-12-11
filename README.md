# Điều phối giao hàng hoa tươi – Đi hàng & Tìm nhà xe

Hai công cụ nội bộ cho một nhà vườn bán hoa sỉ ở Đà Lạt, gửi hàng đi khắp các tỉnh bằng xe khách. Bản trong repo này là **bản demo**, chạy ngay trên trình duyệt.

**▶ [Mở trang giới thiệu và demo](https://mylinh-le.github.io/demo-dieu-phoi/)** · [Đi hàng](https://mylinh-le.github.io/demo-dieu-phoi/app.html) · [Tìm nhà xe](https://mylinh-le.github.io/demo-dieu-phoi/timnhaxe.html)

## Vai trò của tôi

- Phân tích nhu cầu của điều phối, kho và sale; thiết kế quy trình từ chốt ngày nhận, cắt hoa, đóng hàng đến bàn giao nhà xe.
- Xác định và chuẩn hóa quy tắc ngày đi, vùng giao, phân quyền và các tình huống ngoại lệ như xe trễ, đổi xe, thiếu dữ liệu.
- Thiết kế phiếu in, kiểm thử và triển khai; phát triển mã nguồn với sự hỗ trợ của trợ lý AI (Claude).

## Kết quả vận hành

- **Thực tế:** đã sử dụng để điều phối **368 đơn hàng**.
- **Thử tải:** với **700 đơn**, hệ thống vẫn hoạt động ổn định, không ghi nhận lỗi hệ thống trong quá trình thử nghiệm.
- Số đơn và biểu đồ trong bản demo được tạo từ dữ liệu giả lập, tách biệt với số liệu vận hành thực tế trên.

## Thử trong 2 phút

1. Mở **Đi hàng**, chọn vai **Điều phối**; xem **Theo ngày đi** và **Lịch cắt hàng** để thấy cách gom đơn và tính lượng hoa cần chuẩn bị.
2. Mở **Cần kiểm tra** để xem đơn thiếu dữ liệu và khách cần báo trễ; đổi sang vai **Sale** để đối chiếu quyền xem và sửa.
3. Mở **Tìm nhà xe**, chọn một địa chỉ mẫu để xem xe được xếp hạng theo quận/huyện, trạm trả hàng và vùng giao.

Có thể tải repo về rồi mở `index.html`. Tài khoản dưới đây chỉ dùng cho bản demo:

| Vai trò | Tên đăng nhập / mã PIN | Làm được gì |
|---|---|---|
| Điều phối | `dieuphoi` / `1234` | Xem, đổi xe, dời đơn, sửa lỗi dữ liệu, xem nhật ký |
| Kho | `kho` / `1111` | Xem, tick "Đã đóng", in phiếu |
| Sale | `sale` / `2222` | Chỉ xem và in |

![Trang giới thiệu](anh/gioi-thieu.png)

## Bài toán

- Hoa tươi chỉ cắt trước **1 ngày** rồi phải lên xe.
- Mỗi đợt bán có hàng trăm đơn sỉ, mỗi đơn một ngày nhận khác nhau. Mỗi tỉnh đi một nhà xe khác nhau.
- Đơn chốt trên Pancake và đổ về Google Sheet, nhưng kho không biết **hôm nay cắt gì, đóng đơn nào, giao xe nào**.
- Khi xe trễ, đơn rớt sang hôm sau. Giấy bàn giao làm tay.

## Công cụ 1 – Đi hàng (cho điều phối và kho)

![Đi hàng](anh/di-hang.png)

- **Tự tính ngày đi** của từng đơn từ ngày nhận và tỉnh nhận (theo tỉnh cũ):
  - Đi trước **2 ngày**: đảo, Nghệ An trở ra Bắc, Hà Tĩnh đến Đà Nẵng.
  - Đi trước **1 ngày**: Quảng Nam trở vào.
- **Lịch cắt hàng:** mỗi ngày cần cắt bao nhiêu bó từng mẫu, cho chuyến nào.
- **Nhà xe × ngày:** mỗi xe nhận bao nhiêu đơn và thùng mỗi ngày, để báo xe trước ngày cao điểm.
- **Xử lý ngoại lệ:**
  - Đổi xe, hoặc dời đơn trễ xe sang hôm sau (từng đơn hoặc cả loạt).
  - Tự cộng thêm ngày nhận và lập danh sách khách cần gọi báo trễ.
  - Hàng đã cắt không bị cộng trùng vào lịch cắt.
- **In ấn:** checklist điều phối, phiếu bàn giao có ô ký cho từng nhà xe, tem dán thùng (2 tem/A4 hoặc khổ 100×150). In cả ngày hoặc chọn từng đơn.
- **Kiểm tra dữ liệu:** báo đơn thiếu ngày nhận, thiếu nhà xe, ngày đóng lệch quy tắc, và sửa được ngay trên web.
- **Phân quyền và nhật ký:** tài khoản riêng theo vai trò; mọi thao tác ghi lại ai làm, lúc nào.

![Phiếu bàn giao](anh/phieu-ban-giao.png)

## Công cụ 2 – Tìm nhà xe (cho sale)

![Tìm nhà xe](anh/tim-nha-xe.png)

- Sale nhập địa chỉ khách. Công cụ nhận diện **tỉnh cũ** và quận/huyện rồi xếp hạng nhà xe theo thứ tự:
  1. Đi qua đúng huyện, có trạm trả hàng, hoặc giao tận nơi khu vực đó.
  2. Các xe chỉ đi cùng tỉnh.
- Kèm kết luận: nhận đơn được, hay cần gọi nhà xe xác nhận trước.
- Phân biệt xe **thả dọc đường** với xe **chỉ trả tại trạm**. Có quy tắc vùng giao tận nơi riêng cho từng xe.
- Ở bản gốc, danh bạ được làm giàu dần: trợ lý AI đề xuất tuyến và điểm mới, người quản lý duyệt ngay trong Google Sheet.

## Cách xây dựng

- **Bản gốc:** n8n (chạy trên n8n Cloud) tự lấy đơn từ Pancake đổ về Google Sheet. Google Apps Script (web app) đọc Sheet để tính ngày đi, lịch cắt, nhà xe và in phiếu.
  - File đơn từ Pancake chỉ được đọc. Mọi điều chỉnh lưu ở tab riêng và hoàn tác được.
- **Bản demo:** chạy chính mã Apps Script đó ngay trong trình duyệt, với Google Sheet và các hàm Google được giả lập trên bộ nhớ (`engine.js`).

## Các file

| File | Nội dung |
|---|---|
| `index.html` | Trang giới thiệu dự án |
| `app.html` | Giao diện Đi hàng |
| `engine.js` | Logic Đi hàng (Apps Script) + bộ giả lập Google Sheet + dữ liệu demo |
| `timnhaxe.html` | Giao diện Tìm nhà xe |
| `tnx_data.js` | Danh bạ nhà xe công khai, trạm trả hàng, quy tắc vùng giao |

## Về dữ liệu

- **Đi hàng:** toàn bộ đơn, tên khách, địa chỉ, số điện thoại (bắt đầu bằng 0009) và tên nhà xe đều do máy sinh ngẫu nhiên. Không liên quan đến người hay doanh nghiệp thật.
- **Tìm nhà xe:** chỉ gồm nhà xe khách có thông tin công khai (tổng đài, văn phòng, bến xe, website), cùng địa chỉ trạm công khai. Số di động được che bớt; không có ghi chú nội bộ.
- Thay đổi khi dùng thử chỉ lưu trên trình duyệt của bạn. Bấm "Khôi phục dữ liệu demo" để làm lại từ đầu.
