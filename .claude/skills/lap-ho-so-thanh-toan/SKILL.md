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
| `lap_dot_moi.ps1 -Truoc <đợt trước.xlsx> -Dot N -Ra <đợt N.xlsx> [-TuNgay dd/MM/yyyy -DenNgay dd/MM/yyyy] [-DaThanhToan <số tiền>] [-Duyet <duyet.csv>]` | Chuyển đợt: THKL E = G cũ (hoặc KL được duyệt), chỉnh làm tròn KLHT M khớp đợt trước, thêm "Thanh toán đợt N-1" vào GTTT (i) (số duyệt nếu có), đổi số đợt và ngày, sửa công thức phụ thuộc dấu thập phân, tự kiểm tra (5 mục phải ĐẠT). `duyet.csv`: mỗi dòng `dòng THKL;KL lũy kế được duyệt`. Thiếu số duyệt thì dùng số trình và ghi [CẦN XÁC NHẬN]. ~20 giây. |
| `ghi_dbkl.ps1 -File <đợt N.xlsx> -Json <dòng.json> [-ThuTruoc]` | Chèn mục + dòng chi tiết vào cuối một công việc DBKL (hoặc ngay sau dòng `chenSau` để đặt cạnh mục cùng tầng), chép định dạng dòng mẫu, nới SUBTOTAL của dòng công việc. Định dạng JSON và ký hiệu `{r} {r+1} {muc} {cuoi} {cv}` ghi ở đầu file script. |
| `tom_tat_dot.ps1 -File <đợt N.xlsx>` | Liệt kê công việc có KL kỳ này, giá trị, các số GTTT (c)…(k), kiểm tra đẳng thức và ô lỗi; ghi file "- tom tat.txt". |
| `node read_dwg.mjs <bản vẽ.dwg> <ra.json>` | Đọc DWG không cần AutoCAD (đơn vị mm). Cảnh báo "error code: 68" là bình thường. |

Máy không có Python: đừng dùng `doi_chieu_dbkl.py`; đối chiếu bằng `node -e` trên file JSON.
Script PowerShell phải lưu UTF-8 có BOM (PowerShell 5.1 đọc sai tiếng Việt nếu không có BOM). Trong PowerShell tên biến không phân biệt hoa thường (`$f` và `$F` là một biến).

## Quy trình

1. **Xác định đợt.** N = số đợt lớn nhất đã có file + 1, hoặc theo lời người dùng. Ngày kỳ mặc định lùi 1 tháng so với đợt trước (đợt 9: 16/10–15/11/2026); hỏi nếu người dùng nói khác.
   **Hỏi số duyệt của đợt trước** (xem "Học từ các đợt trước"): file Excel đã duyệt, hoặc số tiền thực nhận và các công việc bị cắt. Có file đã duyệt thì dùng nó làm `-Truoc`; có số thì truyền `-DaThanhToan`/`-Duyet`. Chưa có thì vẫn làm, nhưng file nền là TẠM và phải nói rõ.
2. **Tạo file nền.** Nếu `Đợt N\HỒ SƠ THANH TOÁN ĐỢT N.xlsx` chưa có: chạy `lap_dot_moi.ps1`. Có rồi thì làm tiếp trên file đó (không tạo lại, sẽ mất dòng đã chèn). Mục kiểm tra nào LỖI thì dừng, báo người dùng.
3. **Đề xuất phạm vi đợt** từ `C:\Users\Asus\OneDrive\Tài liệu\New folder\01. HỒ SƠ GIÁ TRỊ...\Theo dõi Claim 333A.Central.xlsx` (sheet "Kết cấu": tầng × Block 4.6/4.7, ô "Claim N" = đã đưa vào đợt N; sheet "Xây tô"). Ô còn trống liền sau phần đã claim là việc dự kiến đợt này. Đối chiếu với bản vẽ người dùng bỏ vào; tầng nào thiếu bản vẽ thì báo.
4. **Đọc bản vẽ mới** trong `Đợt N\Bản vẽ\`. Với mỗi DWG: `read_dwg.mjs` ra scratchpad, đếm đối tượng theo layer, xác định block, tầng, loại công việc từ tên file và layer.
   - Tìm bản vẽ cùng tên trong cột "Tên BV CAD hoàn công" (R ở DBKL-HT, Q ở DBKL-KC) của file đợt N: có thì đây là bản cập nhật, đối chiếu với dòng cũ và chỉ thêm phần mới/chênh lệch; không có thì là hạng mục mới.
   - Tường xây, bổ trụ, lanh tô, giằng tường, chân cơ: bóc tự động theo layer (skill `qs-dbkl-central-333a` mục 8).
   - Bản vẽ thép: thử đọc bảng thống kê thép từ TEXT/MTEXT trong bản vẽ; nếu không đọc chắc chắn được thì liệt kê để người dùng cung cấp bảng thống kê, không tự đoán.
5. **Soạn dòng DBKL** theo đúng skill `qs-dbkl-central-333a`: đọc bản mới nhất ở `d:\Quanlyqs\skills\qs-dbkl-central-333a\SKILL.md` (có thêm mục 5b phần kết cấu, 5c những gì CĐT đã cắt, và cẩm nang từng công việc `cam-nang-cong-viec.md` cùng thư mục), bản đồng bộ từ claude.ai có thể cũ hơn: ba cấp dòng, diễn giải cột C, công thức theo cote, ký hiệu bản vẽ, BBNT. Cột L dòng mục ghi `Đợt N`. Lấy một mục cùng loại ở đợt trước làm mẫu (cả công thức lẫn dòng mẫu định dạng). Chiều cao tầng, cote: lấy từ mục cùng loại đã có; không có thì hỏi.
6. **Ghi vào file**: mỗi công việc một JSON, chạy `ghi_dbkl.ps1 -ThuTruoc` xem vị trí, rồi chạy thật. Mặc định chèn cuối công việc (thứ tự thời gian, như các đợt trước). Khi công việc đã có mục cùng tầng/cấu kiện ở đợt trước (ví dụ sàn môi tầng 12 ở đợt 3 và đợt 8) thì dùng `chenSau` để đặt ngay dưới mục đó. Một công việc mà dùng chung khối lượng với công việc khác (ván khuôn tham chiếu dòng bê tông) thì tham chiếu ô như mẫu.
7. **Kiểm tra và tóm tắt**: chạy `tom_tat_dot.ps1`. Phải: đẳng thức F32 đúng, không ô lỗi, không KL kỳ này âm (nếu âm phải giải thích). Đối chiếu số lượng cấu kiện CAD với số bộ phận trong bảng theo tiết diện.
8. **Giao kết quả**: đường dẫn file Excel, bảng công việc kỳ này (KL, giá trị), (d) và (k), cùng danh sách việc người dùng phải xác nhận/bổ sung:
   - khấu trừ khác mới của đợt (TBP phạt, thiếu HSPL/HSCL) ở GTTT mục (j);
   - mã BBNT mới (không tự đặt), chiều cao/cote phải hỏi, đối tượng lạ trên layer (kèm tọa độ);
   - sheet THEO DÕI KLTT (hạng mục đã/chưa thi công) nếu có hạng mục mới;
   - ngày phát hành, ngày ký ở COVER/GTTT;
   - nếu file nền dùng số trình của đợt trước: nhắc chạy lại khi có số duyệt;
   - đề nghị ghi "Claim N" vào Theo dõi Claim cho phần đã đưa vào đợt (chỉ ghi khi người dùng đồng ý).

## Học từ các đợt trước (HSTT đợt 01–07, 09)

Nguồn: `C:\Users\Asus\OneDrive\Central\High-Rise\QS\4. Hồ sơ giá trị Block 4.6, 4.7\HSTT Đợt 0N HĐ 333A.2025.xlsx` (chưa có đợt 8).

**Số duyệt thấp hơn số trình gần như mọi đợt.** Ở đợt sau, lũy kế kỳ trước (e) và dòng "Thanh toán đợt N-1" lấy theo số được duyệt:

đợt 2–7 đều bị cắt, từ vài triệu đến hơn 1 tỷ đồng mỗi đợt (đợt 6 nhiều nhất). So bằng cách đọc GTTT (k) của đợt N và dòng "Thanh toán đợt N" ở mục (i) của đợt N+1.

Kiểu cắt đã gặp: chỉ nhận 70% (ván khuôn, hố ga, bê tông lỗ neo) hoặc 90% (bê tông vách); hạng mục bị loại (phụ gia R7, đập đầu cọc) để bằng 0 (KLHT `J = THKL!G*0`). Phần bị cắt thành (d) dương ở đợt sau và được trình lại khi bổ sung đủ hồ sơ.

**Bố cục file thay đổi qua các đợt**; script chỉ dùng cho bố cục từ đợt 9:
- đợt 1–4: sheet DBKL-BLOCK 4.6/4.7, thép tách theo IPC;
- đợt 5: tách DBKL-KC, gộp thép vào DBKL-THÉP 4.6/4.7;
- đợt 6: thêm DBKL-HT, DBKL-THÉP LT-BT;
- đợt 7: PBGT đổi thành PBTS, thêm DBKL-MEP;
- đợt 9: thêm THỐNG KÊ, KLHT kiểu J/L/M/N "lũy kế trước".

Gặp file bố cục cũ thì dừng và báo người dùng.

**Ngày kỳ** không đều: đợt 1 01/11/2025–10/01/2026; 2: 01/03–01/05; 3: 01/05–01/06; 4: 01/06–01/07; 5: 01/07–25/07; 6: 25/07–20/08; 7: 21/08–15/09; 9: 16/10–15/11/2026. Luôn cho người dùng xác nhận ngày.

**Thép mỗi đợt**: thêm một khối mới ở cuối sheet DBKL-THÉP 4.x, dòng đầu cột A kiểu `CỘT - VÁCH TẦNG HẦM T20 - T22 BLOCK 4.7`, cột AD = `SUBTOTAL(9,AD..)`. Trong DBKL-KC mỗi công việc thép thêm một dòng: C `10. Cột - vách tầng 20 - tầng 22 block 4.7`, I `='DBKL-THÉP 4.7'!AD<dòng>/1000`, J `=PRODUCT(F:I)`, K `=J*E`, L `Đợt N`, N liệt kê mã BBNT (`1/NOQ/CEN/KC/4.7/CVT20, CTB, DST21/BBNT`).

**GTTT (j) khấu trừ khác**: mỗi khoản một dòng, cột E ghi đợt phát sinh; giữ nguyên các khoản cũ.

**Sheet THEO DÕI KLTT** không được cập nhật từ đợt 2: không dựa vào, không sửa trừ khi người dùng yêu cầu.

## Không làm

- Không sửa file đợt trước, không sửa giá trị THKL cột E bằng tay sau khi chuyển đợt.
- Không sửa công thức có sẵn của người dùng, trừ lỗi phụ thuộc dấu thập phân mà `lap_dot_moi.ps1` đã tự sửa và báo.
- Không xóa dòng cũ; khối lượng giảm thì thêm dòng trừ (E âm) có diễn giải.
