---
name: lap-ho-so-thanh-toan
description: Lập hồ sơ thanh toán đợt mới HĐ 333A (Central, Sunset Town Block 4.6/4.7) từ file đợt trước và bản vẽ hoàn công mới, xuất file Excel HỒ SƠ THANH TOÁN ĐỢT N. Dùng khi người dùng nói "làm hồ sơ (thanh toán) đợt N", "đợt mới", "có bản vẽ mới", hoặc bỏ bản vẽ vào thư mục đợt.
---

# Lập hồ sơ thanh toán đợt mới (HĐ 333A)

Người dùng chỉ làm: bỏ bản vẽ hoàn công mới (DWG, kèm PDF nếu có) vào `Đợt NN\Bản vẽ\` rồi nói "làm hồ sơ đợt N".
Mình làm phần còn lại và giao lại file Excel cùng bản tóm tắt.

## Thư mục

```
C:\Users\Asus\OneDrive\Tài liệu\Thanh toán 333A\
  Đợt 09\HỒ SƠ THANH TOÁN ĐỢT 9.xlsx            ← file đợt trước (đã nộp), KHÔNG sửa
  Đợt 10\Bản vẽ\*.dwg                            ← người dùng bỏ bản vẽ mới vào đây
  Đợt 10\HỒ SƠ THANH TOÁN ĐỢT 10.xlsx            ← kết quả
  Đợt 10\HỒ SƠ THANH TOÁN ĐỢT 10 - kiem tra chuyen dot.txt
  Đợt 10\HỒ SƠ THANH TOÁN ĐỢT 10 - tom tat.txt
```

Bộ bản vẽ đầy đủ các đợt trước: `C:\Users\Asus\OneDrive\Tài liệu\New folder\02. BẢN VẼ TÍNH TOÁN-...\02. BẢN VẼ TÍNH TOÁN\2.3 BẢN VẼ HOÀN CÔNG THANH TOÁN\BLOCK 4.x\`.

**Tuyệt đối không chép hồ sơ, bản vẽ, file Excel vào `d:\Quanlyqs`**: repo này tự commit và đẩy lên GitHub công khai sau mỗi lần sửa file. File tạm để ở scratchpad.

## Công cụ (trong `d:\Quanlyqs\tools`)

Chạy bằng `powershell -NoProfile -ExecutionPolicy Bypass -File <script> ...`. Cần Excel trên máy; file Excel kết quả phải đang đóng.

| Script | Việc |
|---|---|
| `lap_dot_moi.ps1 -Truoc <đợt trước.xlsx> -Dot N -Ra <đợt N.xlsx> [-TuNgay dd/MM/yyyy -DenNgay dd/MM/yyyy]` | Chuyển đợt: THKL E = G cũ, chỉnh làm tròn KLHT M khớp đợt trước, thêm "Thanh toán đợt N-1" vào GTTT (i), đổi số đợt và ngày, sửa công thức phụ thuộc dấu thập phân, tự kiểm tra (5 mục phải ĐẠT). ~20 giây. |
| `ghi_dbkl.ps1 -File <đợt N.xlsx> -Json <dòng.json> [-ThuTruoc]` | Chèn mục + dòng chi tiết vào cuối một công việc DBKL, chép định dạng dòng mẫu, nới SUBTOTAL của dòng công việc. Định dạng JSON và ký hiệu `{r} {r+1} {muc} {cuoi} {cv}` ghi ở đầu file script. |
| `tom_tat_dot.ps1 -File <đợt N.xlsx>` | Liệt kê công việc có KL kỳ này, giá trị, các số GTTT (c)…(k), kiểm tra đẳng thức và ô lỗi; ghi file "- tom tat.txt". |
| `node read_dwg.mjs <bản vẽ.dwg> <ra.json>` | Đọc DWG không cần AutoCAD (đơn vị mm). Cảnh báo "error code: 68" là bình thường. |

Máy không có Python: đừng dùng `doi_chieu_dbkl.py`; đối chiếu bằng `node -e` trên file JSON.
Script PowerShell phải lưu UTF-8 có BOM (PowerShell 5.1 đọc sai tiếng Việt nếu không có BOM). Trong PowerShell tên biến không phân biệt hoa thường (`$f` và `$F` là một biến).

## Quy trình

1. **Xác định đợt.** N = số đợt lớn nhất đã có file + 1, hoặc theo lời người dùng. Ngày kỳ mặc định lùi 1 tháng so với đợt trước (đợt 9: 16/10–15/11/2026); hỏi nếu người dùng nói khác.
2. **Tạo file nền.** Nếu `Đợt N\HỒ SƠ THANH TOÁN ĐỢT N.xlsx` chưa có: chạy `lap_dot_moi.ps1`. Có rồi thì làm tiếp trên file đó (không tạo lại, sẽ mất dòng đã chèn). Mục kiểm tra nào LỖI thì dừng, báo người dùng.
3. **Đọc bản vẽ mới** trong `Đợt N\Bản vẽ\`. Với mỗi DWG: `read_dwg.mjs` ra scratchpad, đếm đối tượng theo layer, xác định block, tầng, loại công việc từ tên file và layer.
   - Tìm bản vẽ cùng tên trong cột "Tên BV CAD hoàn công" (R ở DBKL-HT, Q ở DBKL-KC) của file đợt N: có thì đây là bản cập nhật, đối chiếu với dòng cũ và chỉ thêm phần mới/chênh lệch; không có thì là hạng mục mới.
   - Tường xây, bổ trụ, lanh tô, giằng tường, chân cơ: bóc tự động theo layer (skill `qs-dbkl-central-333a` mục 8).
   - Bản vẽ thép: thử đọc bảng thống kê thép từ TEXT/MTEXT trong bản vẽ; nếu không đọc chắc chắn được thì liệt kê để người dùng cung cấp bảng thống kê, không tự đoán.
4. **Soạn dòng DBKL** theo đúng skill `qs-dbkl-central-333a` (đọc skill đó trước): ba cấp dòng, diễn giải cột C, công thức theo cote, ký hiệu bản vẽ, BBNT. Cột L dòng mục ghi `Đợt N`. Lấy một mục cùng loại ở đợt trước làm mẫu (cả công thức lẫn dòng mẫu định dạng). Chiều cao tầng, cote: lấy từ mục cùng loại đã có; không có thì hỏi.
5. **Ghi vào file**: mỗi công việc một JSON, chạy `ghi_dbkl.ps1 -ThuTruoc` xem vị trí, rồi chạy thật. Một công việc mà dùng chung khối lượng với công việc khác (ván khuôn tham chiếu dòng bê tông) thì tham chiếu ô như mẫu.
6. **Kiểm tra và tóm tắt**: chạy `tom_tat_dot.ps1`. Phải: đẳng thức F32 đúng, không ô lỗi, không KL kỳ này âm (nếu âm phải giải thích). Đối chiếu số lượng cấu kiện CAD với số bộ phận trong bảng theo tiết diện.
7. **Giao kết quả**: đường dẫn file Excel, bảng công việc kỳ này (KL, giá trị), (d) và (k), cùng danh sách việc người dùng phải xác nhận/bổ sung:
   - khấu trừ khác mới của đợt (TBP phạt, thiếu HSPL/HSCL) ở GTTT mục (j);
   - mã BBNT mới (không tự đặt), chiều cao/cote phải hỏi, đối tượng lạ trên layer (kèm tọa độ);
   - sheet THEO DÕI KLTT (hạng mục đã/chưa thi công) nếu có hạng mục mới;
   - ngày phát hành, ngày ký ở COVER/GTTT.

## Không làm

- Không sửa file đợt trước, không sửa giá trị THKL cột E bằng tay sau khi chuyển đợt.
- Không sửa công thức có sẵn của người dùng, trừ lỗi phụ thuộc dấu thập phân mà `lap_dot_moi.ps1` đã tự sửa và báo.
- Không xóa dòng cũ; khối lượng giảm thì thêm dòng trừ (E âm) có diễn giải.
