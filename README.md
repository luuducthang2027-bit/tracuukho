# NATCOM Stock Lookup (tracuukho) — v10

**Link dùng:** https://luuducthang2027-bit.github.io/tracuukho/  (cài được như app trên điện thoại)

- 2 mục: **Tổng kho** (Dumez NEW, NOC, Madeline, kho thu hồi công ty) và **Chi nhánh** (8 chi nhánh: NEW / NOC / Thu hồi).
- Dữ liệu từ **1 file** `Bao_cao_ton_kho_dd-mm-yyyy.xls`, lưu trong Google Sheet "ton kho tháng 12" (tài khoản luuducthang2027).
- Mở nhanh: điện thoại nhớ dữ liệu lần trước, chỉ tải lại khi có file mới. Máy chủ có bộ nhớ đệm.
- Admin: nút **Admin** → tài khoản trang chủ AssetHome (admin, hoặc người được tick "Được import dữ liệu" + quyền app "Tra cứu tồn kho").
- EN / VI / HT, tự chọn theo ngôn ngữ máy.

## Cấu trúc
- `index.html`, `manifest.json`, `sw.js`, `icon-*.png` — giao diện (GitHub Pages).
- `apps-script/Code.gs` — máy chủ (API `?api=meta`, `?api=data`, POST login/resume/save).
- `apps-script/Index.html` — giao diện dự phòng trên link `/exec`.

Lần đầu trên dự án Apps Script mới: chạy hàm `CAP_QUYEN_1_LAN` → Cho phép, rồi Triển khai phiên bản mới.
