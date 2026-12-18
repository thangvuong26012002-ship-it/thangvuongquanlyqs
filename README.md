# Quản lý QS

Bộ công cụ khối lượng, claim thanh toán và hồ sơ của Vương Hữu Thắng.

## Trang web

| Thư mục | Nội dung |
|---|---|
| `index.html` | Trang chủ, chọn công cụ |
| `claim/` | Claim HĐ 333A/2025/HĐ/PCC-CENTRAL (Sunset Town Block 4.6, 4.7): dữ liệu đợt 9 có sẵn, tab Nhập dữ liệu, Bảng khối lượng, sơ đồ agent |
| `ho-so/` | Sơ đồ quy trình hồ sơ nghiệm thu |
| `du-toan/` | Sơ đồ quy trình dự toán |

Mở trực tiếp file `index.html` bằng trình duyệt, hoặc bật GitHub Pages (Settings → Pages → Branch `main`, thư mục `/`).

### Trang Claim

- Mở lên là dữ liệu HSTT đợt 9 (284 công việc, sheet KLHT). Nút **Tất cả / Block 4.6 / Block 4.7** để lọc.
- Đợt mới: tab **Bảng khối lượng** → **Tải file Excel khối lượng** → chọn file hồ sơ thanh toán (trang tự tìm sheet KLHT).
- Tỷ lệ theo HĐ 333A: thu hồi tạm ứng 32%, giữ lại 10% (trên giá trị gồm VAT), VAT 8%.
- Chưa trừ các khoản đã thanh toán các đợt trước và khấu trừ khác (mục i, j sheet GTTT).
- Chế độ **trực tiếp** (theo dõi agent chạy) chỉ hoạt động khi mở trang trên claude.ai.

## Lập hồ sơ thanh toán đợt mới

1. Bỏ bản vẽ hoàn công mới vào `OneDrive\Tài liệu\Thanh toán 333A\Đợt NN\Bản vẽ\`.
2. Trong Claude Code mở thư mục này, gõ: **làm hồ sơ đợt N** (hoặc `/lap-ho-so-thanh-toan`).
3. Nhận `Đợt NN\HỒ SƠ THANH TOÁN ĐỢT N.xlsx` và file tóm tắt; bổ sung các mục được nhắc (khấu trừ mới, BBNT mới...).

Hồ sơ và bản vẽ để trong OneDrive, không để trong repo này (repo công khai). Quy trình chi tiết: `.claude/skills/lap-ho-so-thanh-toan/SKILL.md`.

Chạy tay từng bước (cần Excel):

```powershell
cd tools
# chuyển đợt: lũy kế kỳ trước, thanh toán đợt trước, số đợt, ngày; tự kiểm tra
# -DaThanhToan: số đợt trước được duyệt; -Duyet: CSV "dòng THKL;KL lũy kế duyệt" cho công việc bị cắt
powershell -ExecutionPolicy Bypass -File lap_dot_moi.ps1 -Truoc "...\Đợt 09\HỒ SƠ THANH TOÁN ĐỢT 9.xlsx" -Dot 10 -Ra "...\Đợt 10\HỒ SƠ THANH TOÁN ĐỢT 10.xlsx" [-DaThanhToan 38000000000 -Duyet duyet.csv]
# chèn dòng bóc khối lượng vào DBKL (định dạng JSON ở đầu script)
powershell -ExecutionPolicy Bypass -File ghi_dbkl.ps1 -File "...\HỒ SƠ THANH TOÁN ĐỢT 10.xlsx" -Json dong-moi.json
# tóm tắt: công việc kỳ này, giá trị, kiểm tra
powershell -ExecutionPolicy Bypass -File tom_tat_dot.ps1 -File "...\HỒ SƠ THANH TOÁN ĐỢT 10.xlsx"
```

## Bóc tách bản vẽ (`boc-tach/`)

Mở `…/boc-tach/`, thả file DWG vào: trang tự đọc bản vẽ ngay trong trình duyệt (WebAssembly, file không gửi đi đâu), bóc theo layer `0AL-…` và xuất Excel theo mẫu DBKL.

- Bổ trụ (`0AL-BỔ TRỤ TR1/TR2`): đếm theo tiết diện, H theo cote `=cote trên - dày sàn - cote dưới`; hình > 250 mm đưa sang Cảnh báo.
- Lanh tô, giằng tường (`0AL-LANH TÔ …`, `0AL-GIẰNG TƯỜNG …`, gộp cả layer con `.1`): chiều dài từng đoạn, tiết diện theo bảng sửa được.
- Tường xây (`0AL-TƯỜNG …`, `0AL-XÂY n HÀNG GẠCH ĐẶC …`): chiều dài theo tim, dày lấy từ tên layer, H theo cote / `COTE +x` trong tên / số hàng gạch.
- Chân cơ (`0AL-VÁN KHUÔN BÊ TÔNG CHÂN CƠ …`): lấy số đo ghi trên bản vẽ (`… m` cho ván khuôn, `… m2` cho bê tông, `80X200MM` cho kích thước); không có nhãn thì lấy theo đường vẽ và báo kiểm tra.
- Bản vẽ bất kỳ: layer `0AL-…` tự nhận theo tên (cột, vách, dầm, sàn, `VÁN KHUÔN … SÀN n`, `VÁN KHUÔN MŨ CỘT/BIÊN/GIẬT CẤP n`, `BÊ TÔNG … n`, `CHIẾM CHỖ`, `LỖ MỞ`); layer khác chọn loại ở tab "Theo layer" (trang nhớ lựa chọn). Layer không rõ loại thì đo diện tích (đường kín) hoặc chiều dài (đường hở).
- Tự bỏ đối tượng vẽ chồng trùng khít và khung bản vẽ vẽ lặp; so tổng đo được với nhãn `… m` / `… m2` ghi trên layer, lệch thì báo.
- Xuất theo công việc như DBKL-HT: bê tông lanh tô/bổ trụ/giằng, cốt thép, ván khuôn lanh tô/bổ trụ/giằng, ván khuôn và bê tông chân cơ, xây tường (≤100, ≤200 mm).
- Ván khuôn: bổ trụ `(a+b)*2 - mặt áp tường` (tự dò tường cắt qua mặt bổ trụ), lanh tô `F*H*2+I*G` (I = dài − 2 gối 0,2), giằng `(F+G+I)*H`.
- Cốt thép: sheet `DBKL-THÉP LT-BT` đúng cột hồ sơ, tính theo kích thước trung bình từng loại; cạnh nhỏ < 150 mm 2 thanh dọc + đai U, từ 150 mm 4 thanh + đai kín; Φ, bước đai, lớp bảo vệ, nối chồng sửa được.
- Chưa tự trừ giao dầm, lỗ cửa; chưa ghi tên trục. Đọc tab Cảnh báo trước khi dùng.
- Chỉ chạy khi mở qua web (GitHub Pages), không chạy khi mở trực tiếp file HTML trên máy.

Thư viện đọc DWG: `@mlightcad/libredwg-web` (GPL-3.0), xem `boc-tach/vendor/libredwg/NOTICE.md`.

## Công cụ đọc bản vẽ (`tools/`)

Không cần AutoCAD. Cần Node.js 18+ và Python 3 có `openpyxl`.

```bash
cd tools
npm install
node read_dwg.mjs "30. BVHC TƯỜNG XÂY TẦNG 2 BLOCK 4.7.dwg" t2.json

# Bổ trụ tầng 2: so số lượng theo tiết diện
python doi_chieu_dbkl.py tiet-dien t2.json "HỒ SƠ THANH TOÁN ĐỢT 9.xlsx" \
  --sheet "DBKL-HT 4.7" --dong 16-104 --layer "0AL-BỔ TRỤ TR1" --layer "0AL-BỔ TRỤ TR2"

# Lanh tô LT-02 tầng 2: so số lượng và chiều dài
python doi_chieu_dbkl.py chieu-dai t2.json "HỒ SƠ THANH TOÁN ĐỢT 9.xlsx" \
  --sheet "DBKL-HT 4.7" --dong 106-256 --loc LT-02 --layer "0AL-LANH TÔ LT-02"
```

Layer con dạng `<layer>.1` được tính gộp (bản vẽ tầng 2 có `0AL-LANH TÔ LT-01.1`).

## Kết quả đối chiếu đã chạy (`reports/`)

| File | Kết quả |
|---|---|
| `DoiChieu_BoTru_T2_B47.xlsx` | Bổ trụ tầng 2 B4.7: 92/94 khớp; 2 hình 340×470 trên layer bổ trụ không có trong DBKL |
| `DoiChieu_LanhTo_GiangTuong_T2_B47.xlsx` | LT-01 62/62 khớp; LT-02 86/86, lệch dài 0,171 m (8 đoạn); GT-01 174/174 khớp |

## Mẫu (`templates/`)

`Mau_KhoiLuong_Claim.xlsx`: mẫu cột để tải lên trang Claim khi không dùng file hồ sơ thanh toán đầy đủ.

## Skill (`skills/qs-dbkl-central-333a/`)

Quy tắc bóc và viết diễn giải theo mẫu sheet DBKL của hồ sơ thanh toán HĐ 333A: bố cục cột, ba cấp dòng, cách ghi diễn giải, công thức theo cote, ký hiệu bản vẽ và BBNT, sheet thép.

## Khoanh trục (cách làm hằng ngày)

Mặc định thả bản vẽ vào Hộp thư đến là bóc full trục (cả bản vẽ), không hỏi gì. Chỉ khi làm một phần bản vẽ thì tích "Khoanh trục" trước khi thả, bản vẽ hiện ra để khoanh: kéo chuột quanh vùng cần làm hồ sơ (lăn chuột phóng to, Shift + kéo để di chuyển), gõ tên trục nếu bản vẽ không có lưới trục, bấm "✓ Xong". Các bàn tự bóc trong vùng đó, khớp BOQ, chờ duyệt và lập Excel hồ sơ.

- Có lưới trục (vòng tròn ghi tên trục, đường trục) trong bản vẽ hoặc trong file lưới trục thả kèm: vùng tự bắt vào trục, tự đặt tên "trục 1-5/A-D", và chọn nhanh "Từ trục … đến …". Ở chế độ "Mỗi cấu kiện một dòng", mỗi dòng chi tiết tự ghi vị trí, vd "BT TR1 trục 2-3/B-C".
- Tên vùng ghi vào dòng mục ("2.1 Bổ trụ tầng 2 – trục 1-5/A-D") và cột Phạm vi của hồ sơ.
- Cùng một bản vẽ làm được nhiều hồ sơ theo từng vùng; vùng trùng với hồ sơ đã có trong cùng đợt bị chặn để không tính hai lần.
- Vùng khoanh được nhớ theo tên file, lần chạy lại hiện sẵn.

## Văn phòng khối lượng (trang Claim, tab Sơ đồ Agent)

Thả bản vẽ DWG vào "Hộp thư đến": hồ sơ tự đi qua Kỹ sư KL → Agent đọc bản vẽ, đo bóc (dùng trang Bóc tách chạy ngầm), khớp BOQ hợp đồng → Kỹ sư KL duyệt (sửa được mã BOQ) → đối chiếu BBNT → Trưởng QS duyệt → lũy kế, kiểm soát vượt HĐ, áp đơn giá, VAT / thu hồi tạm ứng / giữ lại → TVGS duyệt → lập Excel (DBKL + KLHT kỳ này + Đề nghị TT) → CĐT duyệt. Mỗi bàn duyệt có nút ✓ Duyệt / ↺ Trả lại; danh sách hồ sơ lưu trong trình duyệt.

## Máy chủ Google (dùng chung cả phòng)

Thư mục `google/`: `Code.gs` (dự án Apps Script đứng riêng, tự tạo file dữ liệu trong Drive: đăng nhập Google, phân quyền theo vai trò, nhật ký duyệt, email báo, lưu Excel vào Drive; người dùng, vai trò, dữ liệu HĐ, chốt đợt quản lý trên tab Quản trị của trang Claim) và `HUONG-DAN.md` (các bước cài). Trang Claim đọc địa chỉ máy chủ trong `claim/config.js`; để trống thì trang chạy một máy như trước.

## Agent đã học (claim/hoc/)

`kien-thuc-dot9.json` được rút từ HỒ SƠ THANH TOÁN ĐỢT 9 (KLHT → THKL → dòng công việc trong DBKL): với mỗi mã HĐ, những mục và dòng chi tiết bạn đã ghi. Agent Khớp BOQ: tên trùng hạng mục HĐ thì lấy luôn; hai mã sát nhau thì so mẫu dòng chi tiết với cách bạn ghi; lựa chọn Kỹ sư KL sửa ở bàn duyệt được ghi nhớ (trình duyệt và tab QuyTac trên máy chủ). Agent Kiểm soát so tỷ lệ thép/bê tông, ván khuôn/bê tông với lũy kế. Xem trên tab Tài liệu → Sổ tay agent.
