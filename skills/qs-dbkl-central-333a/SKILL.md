---
name: "qs-dbkl-central-333a"
description: "Bóc khối lượng từ bản vẽ hoàn công (DWG) và viết dòng diễn giải đúng mẫu sheet DBKL trong hồ sơ thanh toán HĐ 333A (Central, Sunset Town Block 4.6/4.7); dùng cả để kiểm tra DBKL với bản vẽ."
---

# Bóc khối lượng & diễn giải theo mẫu DBKL – HĐ 333A (Central)

Quy tắc dưới đây rút ra từ file `HỒ SƠ THANH TOÁN ĐỢT 9.xlsx` và các file HSTT đợt 1–7 (HĐ 333A/2025/HĐ/PCC-CENTRAL, gói thầu Thi công phần thô kết cấu Block 4.6, 4.7 – dự án Núi Ông Quán / Sunset Town; bên giao thầu Công ty TNHH Xây dựng Dân dụng Phú Quốc). Mục tiêu: dòng tôi tạo ra phải dán thẳng được vào file hồ sơ của người dùng mà không phải sửa định dạng.

**Bóc công việc nào thì đọc mục công việc đó trong `cam-nang-cong-viec.md` (cùng thư mục) trước khi soạn dòng.** Cẩm nang ghi cho từng công việc trong THKL (móng, hầm, cột, vách, dầm sàn, cầu thang, lanh tô, giằng, chân cơ, xây, trát, ngoại vi, MEP): dòng nào là gốc, công thức J, các dòng trừ bắt buộc, cách đặt tên mục.

Nguyên tắc chung:
- Làm theo đúng mẫu đang có trong file hồ sơ đợt gần nhất. Nếu file mới khác mô tả ở đây, file mới thắng.
- Không bao giờ sửa file hồ sơ gốc. Xuất ra file riêng (hoặc sheet riêng) để người dùng dán vào.
- Mỗi số trên dòng chi tiết phải truy được về bản vẽ: ghi rõ ký hiệu tờ, trục, tên cấu kiện. Công thức kích thước viết dạng cộng trừ theo cote (vd `=13.95-0.16-9.95`), không gõ số đã tính sẵn.

## 1. Cấu trúc file hồ sơ thanh toán

Các sheet theo thứ tự: COVER, GTTT (giá trị thanh toán), PBTS, NKTT, KLHT (KL hoàn thành × đơn giá), THKL (tổng hợp KL), THỐNG KÊ, DBKL-KC 4.6, DBKL-HT 4.6, DBKL-KC 4.7, DBKL-HT 4.7, DBKL-KHÁC, DBKL-MEP, DBKL-THÉP 4.6, DBKL-THÉP 4.7, DBKL-THÉP LT-BT 4.7, VLDV THÉP, THEO DÕI KLTT, TU TT, TIỆN ÍCH.

Luồng số liệu: dòng chi tiết DBKL → dòng công việc DBKL (SUBTOTAL) → THKL cột G `='DBKL-KC 4.6'!K15` (lũy kế đến giai đoạn này) → THKL cột F = G − E (giai đoạn này) → KLHT × đơn giá → GTTT.

GTTT của HĐ 333A: giữ lại 10% × giá trị lũy kế (gồm VAT); hoàn trả tạm ứng 32%; VAT 8%; trừ các khoản đã thanh toán các đợt trước và các khoản khấu trừ khác (TBP phạt, thiếu HSPL/HSCL).

## 2. Bố cục cột sheet DBKL (KC và HT)

Hàng tiêu đề 10–11:

| Cột | Nội dung |
|---|---|
| A | TT (số thứ tự công việc, lấy theo THKL, vd `=THKL!A18`) |
| B | Ký hiệu bản vẽ |
| C | Nội dung công việc / diễn giải |
| D | Đơn vị (dòng công việc) · "Số tầng" (dòng mục) · tiết diện `080x100` hoặc `50x80` (dòng chi tiết) |
| E | Số bộ phận giống nhau (âm khi trừ) · số tầng ở dòng mục |
| F, G, H | Dài, Rộng, Cao (m) |
| I | Diện tích (dùng khi lấy diện tích CAD: "S cad", hoặc chiều dài phần bị trừ) |
| J | KL một bộ phận |
| K | KL toàn bộ |
| L | Ghi chú (đợt, trục, "Highlight màu vàng/đỏ") |
| M | Ký hiệu BBNT vật liệu |
| N | Ký hiệu BBNT công việc |
| O | Cột phụ: "KL 1 tầng" = K/E ở dòng mục; ở DBKL-KC là "Diện tích" (`=E*F*G+I*E`) |
| P | Cột phụ tổng (vd `=SUM(O15:O432)`) |
| Q | Số thứ tự tờ BVHC CAD (`=RIGHT(B16,2)`) — ở DBKL-KC lùi một cột (P) |
| R | Tên BV CAD hoàn công — ở DBKL-KC là cột Q |

Luôn kiểm tra lại hàng tiêu đề của file thực tế trước khi ghi, vì KC và HT lệch nhau một cột ở phần cuối.

## 3. Ba cấp dòng

1. **Dòng công việc** (khớp 1–1 với dòng THKL/KLHT): A = TT, C = tên công việc đúng như hợp đồng, D = đơn vị, J = `=SUBTOTAL(9,J..)`, K = `=SUBTOTAL(9,K..)`; với ván khuôn đơn vị 100m2 thì chia 100: `=SUBTOTAL(9,J..)/100`. O ghi "KL 1 tầng".
2. **Dòng mục** (theo cấu kiện / tầng / bản vẽ): B = ký hiệu bộ bản vẽ (`HS/CEN/SD/HT/003`), C = `2.1 Bổ trụ tầng 2`, `1.4 Giằng móng B3 block 4.7`, `3. Xây tường tầng 3 - tầng 7 (cote đáy dầm sàn)_Tường 80mm`; D = "Số tầng", E = số tầng lặp lại; F hoặc I = tổng chiều dài/diện tích kiểm tra (`=SUMPRODUCT(E..,F..)`); J, K = SUBTOTAL; L = "Đợt n"; N = ký hiệu BBNT; O = `=K/E`; R = tên BV CAD.
3. **Dòng chi tiết**: B = ký hiệu tờ (`HS/CEN/SD/HT/003/08`), C = tên cấu kiện + vị trí, D = tiết diện, E = số lượng, F/G/H = kích thước, J = công thức, K = `=E*J*$E$<dòng mục>`, Q = `=RIGHT(B,2)`.

Khi một khối lượng đã bóc ở công việc khác (vd lanh tô dùng cho cả bê tông và ván khuôn), dòng chi tiết của công việc sau tham chiếu sang dòng gốc (`=B2560`, `=C2560`…) thay vì gõ lại.

## 4. Cách viết diễn giải (cột C)

- Cấu kiện có số lượng: `<Tên>_SL=<n>` — `Đài cọc ĐC1_SL=13`, `GMX2A_SL=2`, `GMX5D.1_SL=1`.
- Cấu kiện theo vị trí: `<Loại> <mã> trục <trục>/<trục>` — `BT TR1 trục 1-2/A-B`, `LT-01 trục 2'-3/C-D`, `GT-01 trục 1/A`, `Tường trục 1-2/A-B`.
- Dòng trừ bắt đầu bằng "Trừ" và E âm: `Trừ giao dầm`, `Trừ giao dầm GMY4A`, `Trừ chân cơ`, `Trừ cọc chiếm chỗ`, `Trừ đài chiếm chỗ`, `Trừ hố pit thang máy loại 1`.
- Phần phụ: `Vát xéo`, `Hố thu 1`, `Hố pit thang máy loại 2`.
- Cọc trừ chiếm chỗ: C = `D800`, D = đường kính (0.8), E = −số cọc, I = diện tích tròn.
- Mục xây tường tách theo cao độ đỉnh tường và chiều dày: `(cote đáy dầm sàn)`, `(cote +2.800)`, `(cote +1.400 - đáy dầm sàn)`, `(cote +đáy dầm sàn môi)`, `(vị trí treo tường 3 hàng gạch đặc)`, kèm `_Tường 80mm` / `_Tường 200mm` / `_Tường 150mm`; mục trừ riêng `_Trừ tường xây gạch đặc 80mm`.
- Cột L ghi trục khi cần (`Trục A'`, `Trục B, C`).

## 5. Quy tắc tính theo loại công việc

**Chiều cao theo cote**: H = cote sàn trên − chiều dày sàn/dầm − cote sàn dưới, viết công thức: `=13.95-0.16-9.95` (tầng 2: sàn dưới 9.95, sàn trên 13.95, sàn dày 0.16). Phần giao dầm: chiều cao `=0.5-0.16` (dầm cao 0.5 trừ sàn 0.16).

**Bê tông lót đài, giằng**: L × W × 0.1; đài không chữ nhật dùng I = diện tích đo trong CAD ("S cad"), H = 0.1. Trừ hố pit, trừ giao giằng (E âm).

**Giằng móng**: D = tiết diện `50x80`, F = chiều dài theo trục, G = bề rộng; trừ giao với dầm khác bằng dòng E âm.

**Bổ trụ (bê tông)**: D = tiết diện dạng `080x100`; F = `=LEFT(D,3)/1000`, G = `=RIGHT(D,3)/1000`, H = chiều cao theo cote; J = `=PRODUCT(F:I)`.

**Bổ trụ (ván khuôn)**: tham chiếu dòng bê tông; F = chu vi trừ các mặt tiếp giáp tường: `=(F+G)*2-0.08*n` (n = số mặt áp tường 80mm); J = `=(F+G)*H` theo mẫu file; đơn vị m2, dòng công việc chia 100.

**Lanh tô (bê tông)**: F = chiều dài = 0.2 + bề rộng lỗ cửa + 0.2 (gối 200 mỗi bên), viết rõ `=0.2+0.83+0.2`; G, H = từ tiết diện `080x200`.

**Lanh tô (ván khuôn)**: I = tổng bề rộng lỗ cửa (đáy); J = `=F*H*2+I*G` (hai mặt bên + đáy).

**Giằng tường**: như lanh tô; F = chiều dài đoạn giằng.

**Chân cơ**: dòng mục theo tầng; chi tiết theo tiết diện: `Chân cơ tường 80x200mm`, F = tổng chiều dài đo CAD, H = chiều cao; ván khuôn tính riêng ở công việc gờ chân tường.

**Xây tường**: chi tiết theo đoạn tường: F = chiều dài (viết cộng các đoạn: `=0.8+0.08+0.73+1`, trừ bề dày bổ trụ: `=0.83-0.08`), G = chiều dày, H = chiều cao theo cote. Trừ: giao dầm (E=−1, H = chiều cao dầm dưới sàn, I = bề rộng dầm), chân cơ (E=−1, H = 0.2, I = chiều dài chân cơ), lanh tô/giằng/bổ trụ nằm trong tường, phần gạch đặc (mục riêng). Tường 80 và 200 là hai công việc khác nhau trong hợp đồng; gạch đặc là công việc riêng.

**Nhân số tầng**: tầng điển hình gom chung một mục (`3.1 Bổ trụ tầng 3 - tầng 7`, E = 5); K chi tiết luôn nhân `$E$<dòng mục>`.

## 5b. Phần kết cấu (DBKL-KC), học từ đợt 1–9

**Dòng nào là gốc, dòng nào tham chiếu.** Mỗi cấu kiện chỉ gõ kích thước một lần, các công việc còn lại tham chiếu sang (`=C6244`, `=E6244`, `=F6244`…):
- Cột, vách: gốc nằm ở **ván khuôn cột** (`Vách P1_SL=4`, F, G, H gõ ở đây); bê tông cột tham chiếu sang.
- Dầm, sàn, gờ, sàn môi, cầu thang: gốc nằm ở **bê tông**; ván khuôn tham chiếu sang.
- Khi thêm đợt mới phải giữ đúng chiều tham chiếu này: sửa kích thước ở dòng gốc, không sửa ở dòng tham chiếu.

**Tên mục và gom tầng.**
- Mục ghi theo đợt đổ: `9.1 Cột - vách tầng 18 - tầng 20 block 4.7`, `9.1 Vách VTB tầng 18 - tầng 20 block 4.7`, `6.3 Gờ ban công tầng 8, 9, 10 block 4.7`, `6.4 Dầm sàn môi tầng 8 đợt 1 block 4.7`. E = số tầng.
- Tên block trong mục phải khớp sheet. Đợt 9 ở DBKL-KC 4.6 có các dòng 3101, 3104, 3113 ghi nhầm "block 4.7": khi chép mục từ block kia phải đổi tên.
- Vách thang chia VTB, VTM1, VTM2, mỗi vách một mục.

**Cấp bê tông theo tầng** (Block 4.7, mỗi cấp là một công việc riêng trong THKL):
- cột và vách đến tầng 10: B45;
- tầng 10–20: B40;
- từ tầng 20: B35;
- dầm sàn: B35.

Khi đợt mới vượt qua tầng chuyển cấp, đặt mục vào đúng công việc của cấp mới. Block 4.6 kiểm tra lại theo bản vẽ.

**Chiều cao cột, vách**: `H = cote sàn trên − dày sàn − cote sàn dưới`, viết `=17.45-0.15-13.95`.

**Số lượng lấy từ tên**: E `=RIGHT(C,1)/1` từ `Vách P1_SL=4` chỉ đúng khi SL < 10. SL từ 10 trở lên thì dùng `=RIGHT(C,2)/1` hoặc gõ số.

**Ván khuôn cột, vách.**
- Cột: J = `(F*2+G*2)*H+I*H`; O = `(F*2+G*2)*E` là chu vi.
- Mỗi cột có các dòng "Trừ giao dầm" ngay dưới, mỗi dầm một dòng:
  - C = `Trừ giao dầm DY-1.1`, D = tiết diện dầm `30x50`, E = −số giao;
  - H = `=RIGHT(D,2)/100-0.15` (chiều cao dầm trừ sàn), I = `=LEFT(D,2)/100` (bề rộng dầm);
  - B = tờ bản vẽ dầm (`.../KC/030/02`).
- Vách ngoài: F = tổng các đoạn + hai đầu (`=(1.25+6.85+3.36)+(0.3*2)`). Vách trong = ngoài trừ góc (`=F_ngoài-0.3*4`). J = F×H.

**Bê tông vách.**
- F là tổng chiều dài theo trục, viết từng đoạn (`=5.11+2+7.1+...`), G = dày.
- Thành vách khu vực cửa lấy theo mặt cắt: dòng tiêu đề `Mặt cắt 1 - 1` chỉ có B và C, các dòng kích thước nằm ngay dưới.
- Lỗ mở: dòng `Trừ lỗ mở xuyên vách`, rồi `Lỗ mở 500x300` với E = −1.
- Trừ giao dầm: E = `-E<dòng vách>`.

**Gờ ban công.**
- F = tổng nhịp + `0.1*n`.
- Đoạn gờ qua cột tách thành dòng riêng không ghi tên, F = `=10*0.35` (số cột × bề rộng cột).
- Ván khuôn gờ: G = F (hai mặt), J = `(F+G)*H`.
- Dòng mục ghi F = `SUMPRODUCT(E..,F..)` để kiểm tra tổng dài.

**Sàn môi và các sàn lấy diện tích CAD**: chi tiết theo mặt cắt (`Mặt cắt A - A`), I = diện tích CAD (m²), H = dày. Ván khuôn dùng lại I.

**Cầu thang bộ.** Theo mặt cắt `1D - 1D`, gồm:
- bản thang: F = chiều dài nghiêng, H = 0.15;
- bậc thang: `Bậc thang 175x280`, F = 0.28, H = `=0.175/2` (tam giác);
- chiếu nghỉ, chiếu tới;
- dầm, cột cầu thang: G, H tách từ tiết diện bằng LEFT/RIGHT.

**Cột P** ở DBKL-KC là số tờ (2, 2.1, 2.2, 15, 39…).

**BBNT kết cấu**:
- dạng `1/NOQ/CEN/KC/4.7/CVT18, CTB, DST19/BBNT`, viết theo đợt đổ: CVT = cột vách tầng, CTB = cầu thang bộ, DST = dầm sàn tầng;
- mục gồm nhiều tầng thì mỗi tầng một dòng trong ô (xuống dòng bằng Alt+Enter).

**Ghi chú cột L đã dùng**:
- `Đợt n` hoặc `Đợt 4, 8` (mục bóc ở nhiều đợt);
- `Chưa thi công`: phần có trong bản vẽ nhưng chưa làm, để KL bằng 0, không xóa;
- `Biên dầm`, `Sàn B2L`, `Trục …`, `3 cạnh`.

**Gạch đặc treo tường** (DBKL-HT): H = `=0.04*3+2*0.01` (3 hàng gạch 40 mm + 2 mạch vữa 10 mm), có Highlight màu theo nhóm ở cột L.

## 5c. Những gì CĐT đã cắt: bóc sao để không bị cắt

So THKL "lũy kế đến giai đoạn này" mà mình trình ở đợt N với "lũy kế đến giai đoạn trước" được ghi nhận ở đợt N+1:

| Đợt | Bị cắt | Mức nhận |
|---|---|---|
| 1 | San sửa hố móng | 58% |
| 2 | Đập đầu cọc D1000/D800, phụ gia đông kết nhanh R7 | 0% |
| 2 | Bê tông tường, vách | 90% |
| 2, 3 | Ván khuôn dầm sàn, cột, vách | 70–72% |
| 4 | Bê tông, thép, ván khuôn cột/vách/dầm sàn | 42–70% |
| 4 | Cầu thang (bê tông, thép, ván khuôn), khoan cấy thép | 0% |
| 6 | Bê tông hố ga, bê tông đường dẫn lỗ khoan neo | 70% |
| 6 | Thuê cẩu thùng | 0% |
| 7, 8 | Khoan cấy D10/D14/D18 | về 0 ở đợt 9 |

Rút ra khi bóc:
- **Ván khuôn** thường chỉ được nhận khoảng 70% khi chưa tháo dỡ (đơn giá là "SXLD, tháo dỡ"). Đã trình đủ 100% thì báo người dùng nguy cơ bị cắt. Phần còn lại trình ở đợt sau, ghi rõ đã tháo dỡ.
- **Không trình** phần chưa có BBNT, chưa có kết quả thí nghiệm hoặc chưa thi công. Đợt 4 trình vượt tiến độ nghiệm thu nên bị cắt 30–58%. Mỗi mục phải có mã BBNT ở cột N khớp đúng tầng.
- **Hạng mục CĐT không công nhận** (phụ gia R7, đập đầu cọc, khoan cấy, cẩu thùng): hỏi người dùng trước khi đưa lại.
- **Bê tông vách** ở đợt 2 chỉ được nhận 90%. Kiểm tra trừ giao dầm, trừ lỗ mở, trừ phần chồng với cột: thiếu dòng trừ là lỗi hay gặp.
- Mức nhận ở bảng trên là quan sát được từ số liệu. Lý do cụ thể từng lần cắt phải hỏi người dùng hoặc đọc biên bản làm việc với CĐT, không suy đoán khi ghi diễn giải.

## 6. Sheet DBKL-THÉP (bảng thống kê thép)

Cột: A cấu kiện, B số hiệu thanh, C–F kích thước các đoạn (mm), G đường kính, H chiều dài 1 thanh `=SUM(C:F)`, I số thanh (vd `=ROUND(D19/150+1,0)` theo bước đai), J số cấu kiện (lấy từ `_SL=n` bằng `=RIGHT(B14,2)`), K tổng `=I*J`, L số mối nối `=IF(H/11700>1,ROUNDDOWN(H/11700,0),"")`, M chiều dài nối `=$F$11*G` (nối 40Φ), N tổng chiều dài (m), O trọng lượng riêng `=PI()*(G/1000)^2*7850/4`, P tổng kg `=N*O`, Q–AC kg theo từng đường kính 6, 8, 10, 12, 14, 16, 18, 20, 22, 25, 28, 32, 40, AD tổng. Dòng cấu kiện: A = số TT, B = `Đài cọc ĐC1_SL=13`, D = ký hiệu tờ `HS/CEN/SD/KC/002/04`, P và AD = SUBTOTAL. Thanh dài hơn 11,7 m phải cộng mối nối.

Thép lanh tô, bổ trụ (DBKL-THÉP LT-BT): dùng kích thước trung bình lấy từ DBKL-HT (Ltb, Wtb, Htb bằng SUMPRODUCT/AVERAGE), chia mục A. BỔ TRỤ (TR1, TR2), B. LANH TÔ (LT-01, LT-02…), theo từng tầng.

## 7. Ký hiệu

- Bản vẽ: `HS/CEN/SD/<KC|HT>/<số bộ>/<số tờ>`; dòng mục chỉ ghi đến số bộ, dòng chi tiết ghi đến số tờ; nhiều tờ: `HS/CEN/SD/HT/003/08 - 10`.
- BBNT công việc: `<số>/NOQ/CEN/<KC|HT>/<4.6|4.7>/<mã CV>/[<tầng>/]BBNT`, vd `1/NOQ/CEN/HT/4.7/LTBT/T2/BBNT`, `1-10/NOQ/CEN/KC/4.7/LM/BBNT`. Mã CV đã gặp: SSTPDC (san sửa), LM (lót móng), LS, LGLS, LTBT (lanh tô bổ trụ), CC (chân cơ), XT (xây tường). Mã mới phải hỏi người dùng, không tự đặt.
- Tên BV CAD hoàn công: đúng tên file DWG bỏ đuôi, vd `30. BVHC TƯỜNG XÂY TẦNG 2 BLOCK 4.7`.

## 8. Đọc bản vẽ DWG

Bản vẽ hoàn công thanh toán nằm ở `02. BẢN VẼ TÍNH TOÁN/2.3 BẢN VẼ HOÀN CÔNG THANH TOÁN/BLOCK 4.x/`. Kết nối autocad-mcp trên máy người dùng chạy backend ezdxf, chỉ mở được DXF. Cách đã chạy được: stage DWG lên workspace, `npm i @mlightcad/libredwg-web`, đọc bằng `LibreDwg.create()` → `dwg_read_data(buf, Dwg_File_Type.DWG)` → `convert()` ra JSON (đơn vị mm), rồi lọc theo layer.

Layer đã gặp ở bản vẽ tường xây (mỗi cấu kiện một layer, rất dễ bóc tự động):
- `0AL-BỔ TRỤ TR1`, `0AL-BỔ TRỤ TR2`: hình chữ nhật kín, kích thước = tiết diện.
- `0AL-LANH TÔ LT-01`, `0AL-LANH TÔ LT-02`, `0AL-GIẰNG TƯỜNG GT-01`: polyline 2 đỉnh, chiều dài = chiều dài cấu kiện.
- `0AL-TƯỜNG GẠCH LỖ NUNG DÀY 80MM`, `…DÀY 200MM`, `0AL-TƯỜNG GẠCH ĐẶC NUNG DÀY 80MM`, `…200MM`, `…80MM SÀN MÔI`, `…80MM CẠNH CỬA`, `0AL-TƯỜNG GẠCH ĐẶC VÀ LỖ NUNG DÀY 80MM`.
- `0AL-VÁN KHUÔN BÊ TÔNG CHÂN CƠ 80MM`, `…200MM`.

Mặt bằng không có chiều cao: lấy cote tầng và chiều cao dầm từ bản vẽ kết cấu hoặc từ dòng DBKL tương ứng đợt trước; nếu không có thì hỏi người dùng, không tự đoán.

## 9. Quy trình

1. Hỏi hoặc xác định: block, tầng, công việc, đợt, bản vẽ dùng.
2. Mở file hồ sơ đợt gần nhất, đọc hàng tiêu đề và một mục cùng loại làm mẫu (công thức + giá trị, hai lần load openpyxl).
3. Đọc DWG, gom cấu kiện theo layer, đo kích thước, gán trục (từ lưới trục trong xref nếu có).
4. Sinh dòng mục + dòng chi tiết đúng mục 2–7, giữ công thức.
5. Kiểm tra: số lượng theo tiết diện CAD = số bộ phận trong bảng; tổng K khớp tính tay; với hạng mục đã có ở đợt trước thì đối chiếu và báo chênh lệch (bảng Tiết diện | CAD | DBKL | Chênh lệch | Kết luận, kèm toạ độ các đối tượng lệch).
6. Xuất file Excel riêng (font Arial, công thức sống, recalc không lỗi), báo những gì cần người dùng xác nhận (chiều cao, mã BBNT mới, đối tượng lạ trên layer).

## 10. Việc cần xác nhận với người dùng khi gặp

- Hệ số trừ ván khuôn bổ trụ `0.08*n`: đã quan sát là trừ mặt áp tường 80mm; với tường 200 hỏi lại.
- Đối tượng trên layer cấu kiện có kích thước bất thường (vd 340×470 trên layer bổ trụ tầng 2): báo kèm toạ độ, không tự đưa vào.
- Highlight màu trong cột L (vàng/đỏ) là đánh dấu của người dùng; giữ nguyên, không tự thêm.