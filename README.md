# Báo cáo biên bản bàn giao – Natcom (Handover Report)

Trang quản lý biên bản xuất kho, giao diện EN / VI / HT, mở từ trang chủ AssetHome.

- `index.html`: trang báo cáo, đọc dữ liệu trực tiếp từ Google Sheet "Handover of asset" qua Apps Script.
- `BaoCao.gs`: bản lưu đoạn mã API đã dán cuối `Code.gs` của dự án Apps Script "inbiên bản".

## Phân quyền (tab `BaoCao_MaXem`, cột D)
| Vai trò | Được làm |
|---|---|
| Admin | Xem, xác nhận, xóa, khôi phục |
| Kế toán | Xem, kiểm soát biên bản nhân viên, xác nhận đã xuất hệ thống chưa |
| Xem (hoặc để trống) | Chỉ xem |

Máy chủ kiểm tra quyền ở từng thao tác. Ghi `Khóa` ở cột Trạng thái để thu lại mã.

## Dữ liệu ghi thêm vào Sheet
- `BaoCao_XacNhan`: trạng thái hệ thống, số phiếu, người và giờ xác nhận.
- `BienBan_DaXoa`: biên bản đã xóa, kèm người xóa, giờ và lý do; khôi phục được từ trang.

Repo công khai nên không chứa dữ liệu và không chứa mã xem.
