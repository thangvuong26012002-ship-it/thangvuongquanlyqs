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
