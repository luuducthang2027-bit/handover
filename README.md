# Báo cáo biên bản bàn giao – Natcom (Handover Report)

Trang quản lý biên bản xuất kho, giao diện EN / VI / HT, mở từ trang chủ AssetHome.

- `index.html`: trang báo cáo, đọc dữ liệu trực tiếp từ Google Sheet "Handover of asset" qua Apps Script.
- `BaoCao.gs`: bản lưu đoạn mã API đã dán cuối `Code.gs` của dự án Apps Script "inbiên bản".

## Xác nhận 2 lần
1. Admin hoặc kế toán import file tổng xuất (Export_Summary). Trang gợi ý phiếu hệ thống cho từng biên bản theo nơi nhận, mã hàng, số lượng, số DC, tài xế và ngày.
2. Nhân viên xuất đối chiếu biên bản của mình và xác nhận.
3. Kế toán kiểm tra lại, duyệt hoặc trả lại kèm lý do.

## Phân quyền (tab `BaoCao_MaXem`, cột D)
| Vai trò | Được làm |
|---|---|
| Admin | Toàn quyền, gồm xóa và khôi phục |
| Kế toán | Xem, import tổng xuất, xác nhận lần 2 |
| Nhân viên | Xem, xác nhận lần 1 biên bản do chính mình xuất. Cột A phải là tên người xuất trên biên bản |
| Xem (hoặc để trống) | Chỉ xem |

Máy chủ kiểm tra quyền ở từng thao tác. Ghi `Khóa` ở cột Trạng thái để thu lại mã.

## Dữ liệu ghi thêm vào Sheet
- `BaoCao_XacNhan`: trạng thái, số phiếu hệ thống, người và giờ của từng lần xác nhận.
- `BaoCao_TongXuat`: phiếu xuất từ kho công ty lấy từ file tổng xuất (không lưu số ID, số điện thoại).
- `BienBan_DaXoa`: biên bản đã xóa, kèm người xóa, giờ và lý do.

Repo công khai nên không chứa dữ liệu và không chứa mã xem.
