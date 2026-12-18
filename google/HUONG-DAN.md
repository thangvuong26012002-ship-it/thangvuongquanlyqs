# Cài máy chủ Google cho Văn phòng khối lượng

Chỉ cài **một lần**, bằng tài khoản Google của người quản trị. Sau đó mọi việc (thêm người, gán vai trò, khoá tài khoản, nạp dữ liệu HĐ, chốt đợt, xem nhật ký) làm trên trang web, tab **Quản trị**. Không phải tạo hay mở Google Sheet: máy chủ tự tạo file dữ liệu trong Drive của bạn và tự quản lý.

## Bước 1. Tạo Client ID đăng nhập Google

1. Vào https://console.cloud.google.com → tạo dự án mới (ví dụ `van-phong-kl`).
2. **APIs & Services → OAuth consent screen**: loại **External**, điền tên ứng dụng và email liên hệ, lưu, rồi bấm **Publish app**. Ứng dụng chỉ dùng quyền cơ bản (email, tên). Nếu để chế độ Testing thì chỉ các email trong mục Test users đăng nhập được.
3. **APIs & Services → Credentials → Create credentials → OAuth client ID**:
   - Application type: **Web application**
   - Authorized JavaScript origins: `https://thangvuong26012002-ship-it.github.io`
4. Chép **Client ID** (dạng `….apps.googleusercontent.com`). Đây không phải mật khẩu.

## Bước 2. Dán mã máy chủ

1. Mở https://script.new (tạo dự án Apps Script mới), đặt tên `Văn phòng khối lượng`.
2. Xoá hết nội dung `Code.gs`, dán toàn bộ file `google/Code.gs` trong repo.
3. Ở dòng đầu file, điền Client ID vào giữa hai dấu nháy:
   `const CLIENT_ID_MAC_DINH = '….apps.googleusercontent.com';`
4. Bấm **Lưu**, chọn hàm `caiDat` ở thanh trên, bấm **Chạy**.
5. Google hỏi cấp quyền: chọn tài khoản → **Nâng cao → Đi tới Văn phòng khối lượng (không an toàn) → Cho phép**. Cảnh báo này hiện ra vì đây là mã tự viết, chưa qua Google duyệt.
   - Kết quả: Drive của bạn có file `Văn phòng khối lượng – dữ liệu (không sửa tay)` và thư mục `Văn phòng khối lượng – Hồ sơ`; tài khoản của bạn là Quản trị + Kỹ sư KL.

## Bước 3. Triển khai thành ứng dụng web

1. **Triển khai → Triển khai mới → biểu tượng bánh răng → Ứng dụng web**.
2. Thực thi với tư cách: **Tôi**. Ai có quyền truy cập: **Bất kỳ ai**.
   Ai cũng gọi tới được địa chỉ này, nhưng máy chủ chỉ trả dữ liệu cho người đăng nhập Google mà quản trị đã thêm trên trang.
3. Bấm **Triển khai**, chép **URL ứng dụng web** (kết thúc bằng `/exec`).

## Bước 4. Nối trang web

Gửi URL `/exec` và Client ID cho Claude để ghi vào `claim/config.js`: cả phòng mở trang là dùng được.
(Hoặc tự dán trên trang: **Sơ đồ Agent → Hộp thư đến → ⚙ → Lưu & kết nối**, chỉ áp dụng cho máy đó.)

## Bước 5. Làm trên web

Mở trang Claim → **Đăng nhập Google** → tab **Quản trị**:

1. **Dữ liệu hợp đồng → Nạp lại từ bảng đang mở**: đưa bảng khối lượng HĐ (HSTT đợt 9) lên máy chủ.
2. **Người dùng**: nhập email Google, họ tên, tick vai trò → **+ Thêm**. Vai trò:
   - **Kỹ sư KL**: thả bản vẽ, nộp hồ sơ
   - **Trưởng QS**, **TVGS**, **CĐT**: duyệt hoặc trả lại ở bàn của mình
   - **Quản trị**: quản lý người dùng, dữ liệu HĐ, chốt đợt, huỷ hồ sơ

   Người nghỉ: bỏ tick **Đang dùng** → **Lưu** (tài khoản bị khoá, lịch sử vẫn giữ).
3. **Quy tắc duyệt**: bật “Người nộp không được tự duyệt” khi cả phòng cùng dùng.
4. Chia sẻ thư mục Drive `Văn phòng khối lượng – Hồ sơ` (quyền **Người xem**) cho người cần mở file Excel hồ sơ.

## Luồng làm việc hằng ngày

1. Kỹ sư KL thả bản vẽ → trang tự bóc, khớp BOQ → rà, sửa mã BOQ nếu cần → **Duyệt** → hồ sơ và file Excel nộp lên máy chủ.
2. Trưởng QS → TVGS → CĐT lần lượt đăng nhập, bấm **✓ Duyệt** (ý kiến không bắt buộc) hoặc **↺ Trả lại** (bắt buộc ghi lý do). Mỗi bước có email báo bàn kế tiếp.
3. Bị trả lại: Kỹ sư KL sửa rồi thả lại cùng bản vẽ → nộp lại thành phiên bản mới.
4. Hết đợt: **Quản trị → Chốt đợt** (quản trị hoặc CĐT). **⬇ Hồ sơ tổng đợt** gộp mọi hồ sơ đã duyệt thành một file.

Mọi thao tác được ghi vào **Nhật ký hệ thống** (tab Quản trị) kèm người, giờ, ý kiến.

## Lưu ý

- File dữ liệu trong Drive chỉ dùng để sao lưu (**Tệp → Tạo bản sao**, nên làm mỗi lần chốt đợt). Không sửa tay.
- Tài khoản Gmail thường gửi được khoảng 100 người nhận email/ngày; quá thì email báo dừng tới hôm sau, việc duyệt vẫn chạy bình thường.
- Duyệt trên trang là kiểm soát nội bộ; giá trị pháp lý vẫn là chữ ký trên hồ sơ giấy hoặc chữ ký số.
- Cập nhật mã máy chủ về sau: dán `Code.gs` mới (giữ dòng Client ID) → **Triển khai → Quản lý bản triển khai → bút chì → Phiên bản mới → Triển khai**. URL `/exec` giữ nguyên.
