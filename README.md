# Báo cáo biên bản bàn giao – Natcom (Handover Report)

Trang quản lý biên bản xuất kho, giao diện EN / VI / HT, mở từ trang chủ AssetHome.

- `index.html`: trang báo cáo, đọc dữ liệu trực tiếp từ Google Sheet "Handover of asset" qua Apps Script.
- `BaoCao.gs`: bản lưu đoạn mã API đã dán cuối `Code.gs` của dự án Apps Script "inbiên bản".

## Xác nhận 2 lần
1. Admin hoặc kế toán import file tổng xuất (Export_Summary). Trang gợi ý phiếu hệ thống cho từng biên bản theo nơi nhận, mã hàng, số lượng, số DC, tài xế và ngày.
2. Nhân viên xuất đối chiếu biên bản của mình và xác nhận.
3. Kế toán kiểm tra lại, duyệt hoặc trả lại kèm lý do.

## Tab Trùng lặp
Gom các biên bản bị lưu nhiều lần: bản lưu cuối là bản được tính, các bản còn lại là bản thừa. Mở thẳng bằng `#trung` (mục "Biên bản bàn giao trùng lặp" trên AssetHome). Admin xóa được từng nhóm hoặc tất cả; bản đã xóa nằm ở `BienBan_DaXoa` và khôi phục được.

## Đăng nhập và tài khoản
Mỗi người đăng nhập bằng tên và mật khẩu riêng. Admin tạo, sửa, khóa, xóa tài khoản trong tab **Tài khoản** của app. Mỗi người tự đổi được mật khẩu của mình. Vào từ AssetHome thì đăng nhập tự động nếu tài khoản đã được liên kết ở trang chủ.

| Vai trò | Được làm |
|---|---|
| Admin | Toàn quyền, gồm tạo tài khoản, xóa và khôi phục biên bản |
| Kế toán | Xem, import tổng xuất, xác nhận lần 2 |
| Nhân viên | Xem, xác nhận lần 1 biên bản do chính mình xuất |
| Người xem | Chỉ xem |

Máy chủ kiểm tra quyền ở từng thao tác. Sai mật khẩu nhiều lần thì bị chặn tạm 10 phút. Đặt lại mật khẩu hoặc khóa tài khoản thì các máy đang mở bị đăng xuất.

## Dữ liệu ghi thêm vào Sheet
- `BaoCao_XacNhan`: trạng thái, số phiếu hệ thống, người và giờ của từng lần xác nhận.
- `BaoCao_TongXuat`: phiếu xuất từ kho công ty lấy từ file tổng xuất (không lưu số ID, số điện thoại).
- `BaoCao_TaiKhoan`: tài khoản; mật khẩu chỉ lưu dạng băm.
- `BaoCao_Phien`: phiên đăng nhập (60 ngày), mã phiên chỉ lưu dạng băm.
- `BienBan_DaXoa`: biên bản đã xóa, kèm người xóa, giờ và lý do.

Repo công khai nên không chứa dữ liệu và không chứa mật khẩu.
