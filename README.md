# NATCOM Stock Lookup (tracuukho) — v9

Web app Google Apps Script (gắn vào Google Sheet) tra cứu tồn kho NATCOM. Một link duy nhất, 2 mục:

- **Tổng kho / Main warehouses**: Dumez NEW (`NATCOM_NEW`), NOC (`NATCOM_NOC`), Madeline (`NATCOM_NEW_CAP`) và các kho thu hồi công ty (`NATCOM_ROTATIONAL*`).
- **Chi nhánh / Branches**: 8 chi nhánh ART, CEN, NOR, NOT, OUE01–03, SUD — lọc NEW / NOC / Thu hồi (ROT).

Dữ liệu lấy từ **1 file duy nhất** `Bao_cao_ton_kho_dd-mm-yyyy.xls`, lưu ở tab `TonKho_ChiNhanh`.

Cập nhật dữ liệu: bấm **Admin** trên trang, đăng nhập bằng **tài khoản trang chủ AssetHome** (admin, hoặc tài khoản được tick "Được import dữ liệu" và có quyền app "Tra cứu tồn kho"). Máy tự nhớ phiên đăng nhập.

Lần đầu: trong trình soạn thảo Apps Script chọn hàm `CAP_QUYEN_1_LAN` → Chạy → Cho phép (quyền kết nối tới trang chủ).

Giao diện EN / VI / HT.

Link đang dùng: https://script.google.com/macros/s/AKfycbzchwT4Wm9EmK0nDT3PeMwAzb5by8XmgtcSBB8y9l69LaJ24QtrHDMjMJLLrO_KvHWF3A/exec
