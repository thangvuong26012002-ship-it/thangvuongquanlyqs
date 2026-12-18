# Cài máy chủ Google cho Văn phòng khối lượng

Máy chủ gồm một Google Sheet (cơ sở dữ liệu), mã Apps Script `Code.gs` gắn vào Sheet đó (kiểm tra đăng nhập, phân quyền, gửi email) và một thư mục Google Drive chứa file Excel hồ sơ. Trang web vẫn ở GitHub Pages như cũ.

Làm một lần, bằng tài khoản Google của người quản trị.

## 1. Tạo Sheet và dán mã

1. Vào Google Drive, tạo **Google Trang tính** mới, đặt tên ví dụ `Văn phòng khối lượng – HĐ 333A`.
2. Trong Sheet: **Tiện ích mở rộng → Apps Script**.
3. Xoá hết nội dung trong `Code.gs`, dán toàn bộ file `google/Code.gs` trong repo, bấm **Lưu**.
4. Chọn hàm `caiDat` ở thanh trên, bấm **Chạy**. Google hỏi cấp quyền: chọn tài khoản → **Nâng cao → Đi tới … (không an toàn) → Cho phép**. Cảnh báo này xuất hiện vì đây là mã tự viết, chưa qua Google duyệt.
   - Kết quả: Sheet có các tab `NguoiDung, HoSo, NhatKy, HopDong, Dot, BBNT`; Drive có thư mục `Văn phòng khối lượng – Hồ sơ`; tài khoản của bạn được ghi vai trò `ADMIN,KSKL`.

## 2. Tạo Google OAuth Client ID (cho nút “Đăng nhập Google”)

1. Vào https://console.cloud.google.com → tạo dự án mới (ví dụ `van-phong-kl`).
2. **APIs & Services → OAuth consent screen** (Màn hình xin phép): loại **External**, điền tên ứng dụng và email liên hệ. Chỉ dùng các quyền cơ bản (email, hồ sơ). Lưu xong bấm **Publish app** (đưa vào sử dụng) để mọi tài khoản Google bạn cấp quyền đều đăng nhập được; để ở chế độ Testing thì chỉ những email thêm vào mục Test users mới đăng nhập được.
3. **APIs & Services → Credentials → Create credentials → OAuth client ID**:
   - Application type: **Web application**
   - Authorized JavaScript origins: `https://thangvuong26012002-ship-it.github.io`
4. Sao chép **Client ID** (dạng `….apps.googleusercontent.com`). Client ID không phải mật khẩu.

## 3. Khai báo cho máy chủ

Trong Apps Script: **Cài đặt dự án (bánh răng) → Thuộc tính tập lệnh → Thêm thuộc tính**:

| Thuộc tính | Giá trị |
|---|---|
| `CLIENT_ID` | Client ID ở bước 2 |
| `APP_URL` | `https://thangvuong26012002-ship-it.github.io/thangvuongquanlyqs/claim/` (đường link ghi trong email báo) |
| `TACH_NHIEM_VU` | để trống khi một mình chạy thử; ghi `TRUE` khi cả phòng dùng để người nộp không tự duyệt các bàn sau |

## 4. Triển khai thành ứng dụng web

1. **Triển khai → Triển khai mới → Chọn loại: Ứng dụng web**.
2. Thực thi với tư cách: **Tôi**. Ai có quyền truy cập: **Bất kỳ ai**. (Ai cũng gọi tới được, nhưng máy chủ chỉ trả dữ liệu cho người đăng nhập Google có tên trong tab `NguoiDung`.)
3. Bấm **Triển khai**, sao chép **URL ứng dụng web** (kết thúc bằng `/exec`).

## 5. Nối trang web

- Gửi URL `/exec` và Client ID cho Claude để ghi vào `claim/config.js`: cả phòng mở trang là dùng được ngay.
- Hoặc tự dán trên trang: tab **Sơ đồ Agent → Hộp thư đến → ⚙** → điền hai ô → **Lưu & kết nối** (chỉ áp dụng cho máy đó).

Sau đó trên trang: **Đăng nhập Google → ⚙ → “Nạp bảng HĐ lên máy chủ”** để đưa bảng khối lượng hợp đồng (lũy kế nền HSTT đợt 9) vào tab `HopDong`.

## 6. Cấp quyền cho người dùng

Thêm từng dòng vào tab `NguoiDung`:

| email | ho_ten | vai_tro | hoat_dong |
|---|---|---|---|
| tenqs@gmail.com | Nguyễn Văn A | TRUONGQS | TRUE |
| tvgs@... | ... | TVGS | TRUE |
| bqlda@... | ... | CDT | TRUE |

Vai trò: `KSKL` (Kỹ sư khối lượng, nộp hồ sơ), `TRUONGQS`, `TVGS`, `CDT`, `ADMIN` (nạp dữ liệu HĐ, huỷ hồ sơ, chốt đợt). Một người nhiều vai trò thì ghi cách nhau dấu phẩy. Nghỉ việc thì đổi `hoat_dong` thành `FALSE`, không xoá dòng.

Chia sẻ thư mục Drive `Văn phòng khối lượng – Hồ sơ` (quyền **Người xem**) cho những ai cần mở file Excel hồ sơ.

## Luồng làm việc

1. Kỹ sư KL thả bản vẽ → trang tự bóc, khớp BOQ → Kỹ sư KL rà, sửa mã BOQ nếu cần → **Duyệt** → hồ sơ và file Excel được nộp lên máy chủ.
2. Trưởng QS → TVGS → CĐT lần lượt mở trang, đăng nhập, bấm **✓ Duyệt** (ý kiến không bắt buộc) hoặc **↺ Trả lại** (bắt buộc ghi lý do). Máy chủ chỉ cho đúng vai trò của bàn đang giữ hồ sơ bấm, và gửi email cho bàn kế tiếp.
3. Bị trả lại: Kỹ sư KL sửa rồi thả lại cùng bản vẽ → nộp lại thành phiên bản mới, đi lại từ Trưởng QS.
4. Hết đợt: ⚙ → **Chốt đợt N** (quản trị hoặc CĐT). Đợt đã chốt không nộp hay huỷ được nữa; khối lượng đã duyệt thành lũy kế nền cho đợt sau. **⬇ Hồ sơ tổng đợt** gộp mọi hồ sơ đã duyệt thành một file.

Mọi thao tác (nộp, duyệt, trả lại, huỷ, chốt đợt, nạp HĐ) được ghi vào tab `NhatKy`, kèm người, giờ, ý kiến.

## Lưu ý vận hành

- Không sửa tay các tab `HoSo`, `NhatKy`. Tab `NguoiDung`, `BBNT` sửa tay được.
- Sao lưu: Google Sheet giữ **Lịch sử phiên bản**. Nên **Tệp → Tạo bản sao** mỗi lần chốt đợt.
- Hạn mức Google: tài khoản Gmail thường gửi được khoảng 100 người nhận email/ngày; quá thì email báo dừng tới hôm sau, việc duyệt vẫn chạy bình thường.
- Duyệt trên trang là kiểm soát nội bộ. Giá trị pháp lý vẫn là chữ ký trên hồ sơ giấy hoặc chữ ký số.
- Sửa `Code.gs` về sau: dán mã mới → **Triển khai → Quản lý bản triển khai → Chỉnh sửa (bút chì) → Phiên bản: Phiên bản mới → Triển khai**. URL `/exec` giữ nguyên.
