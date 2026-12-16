# Báo cáo biên bản bàn giao – Natcom

Trang cho quản lý theo dõi: ai xuất gì, bao nhiêu, cho chi nhánh nào, theo ngày / tuần / tháng.

- `index.html`: trang báo cáo, đọc dữ liệu trực tiếp từ Google Sheet "Handover of asset" qua Apps Script.
- `BaoCao.gs`: bản lưu đoạn mã API chỉ đọc, đã dán cuối `Code.gs` của dự án Apps Script "inbiên bản".

Repo công khai nên không chứa dữ liệu và không chứa mã xem. Mã xem được cấp trong tab `BaoCao_MaXem` của Google Sheet: thêm một dòng để cấp cho người mới, ghi `Khóa` ở cột Trạng thái để thu lại.

Biên bản lưu trùng (cùng ngày, người xuất, người nhận, hàng và số lượng, trong vòng 2 giờ, serial và người chở không mâu thuẫn) được gộp thành một, tính theo bản lưu cuối.
