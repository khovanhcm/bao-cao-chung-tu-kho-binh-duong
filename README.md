# Báo cáo chứng từ kho Bình Dương

Báo cáo **bộ phận đang treo bill**: số chứng từ treo và số trễ (quá N+3) theo bộ phận. Áp dụng cho 8 kho Bình Dương: 8658, 13339, 13322, 2393, 6978, 50423, 50439, 50720.

Trang báo cáo đã ghim: https://claude.ai/artifact/2MYtNth2GxHfETa3hcsSHX

## Luồng chạy tự động (15h30 hằng ngày, trên máy người dùng)

1. **Tải data**: chạy `fetch_bill.js` trong tab `logistic.thegioididong.com/TranportVoucher/ReportBillOfUser` của trình duyệt trong app Claude, khi đã đăng nhập SSO.
   - Gọi `/TranportVoucher/TransportVoucherReportBillExcel` cho 8 kho, khoảng 6 tháng gần nhất.
   - Trình duyệt tải về file `bill_dang_giu_BD_YYYYMMDD_HHMM.xlsx` vào thư mục Downloads.
2. **Xử lý**: chạy `python xu_ly.py <file.xlsx> data.json`. Script lấy các cột A Mã bill, C Tình trạng, E Người đang giữ, F Thời gian nhận, G Nơi gửi, và bỏ bill trùng.
3. **Cập nhật trang**: đăng `data.json` lên artifact. Trang tự đọc file này, và nếu có dữ liệu import tay mới hơn thì ưu tiên dữ liệu import tay.

## Rule (trong trang)

- **Bộ phận**: map mã user ở cột E với sheet "2.DATA NHÂN VIÊN" (Google Sheet "BÁO CÁO BILL ĐANG GIỮ").
  - Nhóm Kho Chi Nhánh ĐMX → Kho Chi Nhánh
  - Nhóm Kho Trung Tâm TGDĐ/ĐMX/AVA → Kho Trung Tâm
  - Nhóm Giao Nhận + Nhóm Tài Xế TGDĐ/ĐMX/AVA → Giao Nhận
  - Nhóm An Khang → Khác
  - Nhân viên đã nghỉ → Nhân viên đã OFF (37652, 170742, 290914, 196286)
  - Bổ sung thêm: 191470 Trương Thái Lâm → Giao Nhận
  - Không có trong danh sách → Ngoài DS nhân viên
- **Trễ**: hôm nay > ngày nhận + 3 ngày.

## Xuất Excel tổng quan T1–T12

`python xuat_excel.py <file TransportVoucher.xlsx> [ket_qua.xlsx]` tạo file Excel gồm 4 sheet:

- **Tổng quan**: số bill treo và trễ theo tháng, tách NB / TD / AK.
- **Bill NB - Nội bộ** và **Bill TD - KD Ngoài**: trạng thái bill theo tháng, kèm bảng theo bộ phận đang giữ.
- **Data**: chi tiết từng bill.

Các số ở 3 sheet đầu là công thức COUNTIFS lấy từ sheet Data. Trên trang web cũng có nút **Xuất Excel** cho ra cùng bố cục (dạng giá trị, không có công thức).

## Trang báo cáo

- `trang/index.html`: mã nguồn trang báo cáo, đã nhúng logo và danh sách nhân viên.
- `trang/nhan_vien.json`: danh sách nhân viên đã dùng để map bộ phận, lấy từ sheet "2.DATA NHÂN VIÊN".

## Lưu ý

- Phiên đăng nhập logistic hết hạn thì bước 1 trả về `ok:false`. Khi đó cần đăng nhập lại trong trình duyệt của app Claude.
- Máy phải bật và app Claude desktop phải mở vào lúc 15h30.
