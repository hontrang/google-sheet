# Data warehouse trên BigQuery

Project `graphite-girder-374314`, dataset `chung_khoan`, vùng `asia-southeast1`. Script: [napBigQuery.mjs](../src/offline/napBigQuery.mjs), chỉ đọc Google Sheet.

## Trạng thái

- 01/01/2027: `lich_su` và `vnindex` đã nạp bằng [01-lich-su-vnindex.sql](bigquery/01-lich-su-vnindex.sql) chạy trong BigQuery Console; số ô và tổng khớp bản xuất từ sheet. Dữ liệu tới hết phiên 31/12/2026.
- 01/01/2027: các bảng còn lại và cột `vnindex.cot_e` đã nạp bằng [02-bang-nho.sql](bigquery/02-bang-nho.sql); số dòng khớp, không bảng nào có hạn tự xoá.
- Ghi hằng ngày: đã deploy lên GAS và cấp quyền ngày 01/01/2027, `dongBoBigQuery` chạy tay thành công.

## Ghi hằng ngày

Trigger `layGiaKhoiLuongKhoiNgoaiMuaBanHangNgay` ghi 4 tab như cũ rồi gọi `dongBoBigQuery()`: đọc 10 phiên cuối trong sheet, nạp vào bảng tạm `tam_lich_su` / `tam_vnindex`, rồi `MERGE` vào `lich_su` / `vnindex` theo mã + ngày. Chạy lại không sinh dòng trùng, phiên lỡ sẽ được bù nếu còn trong 10 phiên cuối. Ô trống trong sheet không xoá giá trị đã có trên BigQuery. Lỗi BigQuery được ghi vào tab `debug`, không làm hỏng việc ghi sheet.

Cần scope `https://www.googleapis.com/auth/bigquery` trong `appsscript.json` của folder `dwClasp` (ngoài repo). Thêm scope thì **mọi trigger của project dừng** cho tới khi chủ sở hữu mở GAS editor, chạy một hàm và cấp quyền lại.

Các bảng nhỏ (mã, quỹ, phái sinh, EPS) không tự cập nhật.

## Theo dõi mức sử dụng

`capNhatMucSuDungBigQuery()` chạy mỗi giờ (trigger riêng, tạo bằng `clasp run dwTaoTriggerMucSuDung`). Hàm lấy lịch sử job và dung lượng bảng qua REST (không tốn truy vấn), ghi vào tab ẩn `BigQuery` của data warehouse: `A:G` lịch sử theo ngày, `I1:K31` 30 ngày gần nhất, `M1:P5` bảng tóm tắt.

Tab `BigQuery` của file chứng khoán hiển thị bảng và 2 biểu đồ, đọc hai vùng sau bằng `IMPORTRANGE`. Đổi vị trí các vùng này thì phải sửa công thức bên đó.

`clasp run` không gọi được các hàm BigQuery vì token của clasp thiếu scope; chạy tay trong GAS editor.

Hai file SQL đọc thẳng Google Sheet qua external table, vùng ô và số liệu đối chiếu cố định theo ngày 01/01/2027. Chúng dùng `CREATE OR REPLACE`, nên chạy lại sẽ thay toàn bộ bảng.

## Cách chạy từ máy

```sh
node src/offline/napBigQuery.mjs xuat     # chụp mọi tab ra backup-dw/bigquery
node src/offline/napBigQuery.mjs chuyen   # chuyển thành bảng, dừng nếu trùng khoá hoặc ô sai kiểu
node src/offline/napBigQuery.mjs nap      # đăng nhập Google trên máy này, nạp, đọc lại và so từng ô
```

`nap` không chạy nếu bảng đích đã có dữ liệu. `--ghi-de` **thay toàn bộ** nội dung bảng, nên đừng dùng khi đã có nguồn khác ghi thêm vào BigQuery.

## Bảng

| Bảng | Nguồn | Một dòng là |
| --- | --- | --- |
| `lich_su` | tab Giá, Khối Lượng, KN Mua, KN Bán | một mã trong một ngày: `gia`, `khoi_luong`, `kn_mua`, `kn_ban` |
| `vnindex` | tab hose | một ngày |
| `ma_chung_khoan` | tab dữ liệu cột A:I và bảng tên J:K | một mã |
| `quy_danh_muc`, `quy_tai_san`, `quy_bao_cao` | tab DC | một khoản nắm giữ / một báo cáo của quỹ DCDS, DCDE |
| `phai_sinh_dao_han` | tab dữ liệu cột BV | một ngày đáo hạn |
| `eps` | tab TRUY VAN cột AI:AK | EPS nhập tay của VND, SSI, HCM theo ngày |

Ô trống và ký hiệu `_` trong sheet thành `NULL`, khác với số 0.

Không đưa lên: các cột tính lại từ bảng khác (dữ liệu L:BU, TRUY VAN), cột DSC, dòng Total của tab DC, tab `cấu hình` và `debug`.

## Chi phí

Nạp theo file và đọc bằng `tabledata.list` không tính phí truy vấn. Tránh streaming insert (có phí). Nên đặt quota "Query usage per day".
