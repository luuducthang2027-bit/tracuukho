# NATCOM Stock Lookup (tracuukho)

Web app Google Apps Script (gắn vào Google Sheet) tra cứu tồn kho NATCOM.

- **NEW / NOC**: tồn kho tổng kho theo serial (tab `TonKho_NEW`, `TonKho_NOC`), có link JSON `?data=1&wh=NEW|NOC` cho app PWA.
- **Branches / Chi nhánh**: kho `_NEW` + `_NOC` của ART, CEN, NOR, NOT, OUE01–03, SUD và Madeline NEW (`NATCOM_NEW_CAP`).
- **Recall (ROT) / Kho thu hồi**: mọi kho có đuôi `..._ROTATIONAL`.
- Dữ liệu Chi nhánh + Thu hồi lấy từ file `Bao_cao_ton_kho_dd-mm-yyyy.xls`, lưu ở tab `TonKho_ChiNhanh`.
- Import dữ liệu: mở `/exec?admin=1`, đăng nhập bằng **tài khoản trang chủ AssetHome** (admin, hoặc tài khoản được tick "Được import dữ liệu" và có quyền app "Tra cứu tồn kho"). Máy tự nhớ phiên đăng nhập; không có mật khẩu riêng.

Triển khai: dán `Code.gs` và `Index.html` vào dự án Apps Script → Triển khai → Quản lý bản triển khai → Phiên bản mới.
