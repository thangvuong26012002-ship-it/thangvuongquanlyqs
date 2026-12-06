# Cẩm nang bóc theo từng công việc (HĐ 333A)

Rút từ HSTT đợt 9 (đã đối chiếu với đợt 1–7): mỗi công việc trong THKL được bóc thế nào trong DBKL.
Đọc cùng `SKILL.md`, gồm bố cục cột, ba cấp dòng và cách ghi ký hiệu. Khi file mới khác cẩm nang thì theo file mới.

Quy ước dùng trong cẩm nang:
- **Gốc** là dòng gõ kích thước. **Tham chiếu** là dòng lấy lại từ gốc (`=C<gốc>`, `=E<gốc>`, `=F<gốc>`…).
- `D` tiết diện dạng `30x50` (cm) thì tách bằng `LEFT(D,2)/100` và `RIGHT(D,2)/100`. Dạng `080x200` (mm) thì dùng `LEFT(D,3)/1000`. Dạng cửa `0930x2215` thì dùng `LEFT(D,4)/1000`.
- K chi tiết = `E*J*$E$<mục>` (nhân số tầng). Riêng phần móng và hầm không có số tầng thì K = `E*J`.
- Công việc đơn vị 100m² thì dòng công việc chia 100: `=SUBTOTAL(9,K..)/100`.

## I. Móng và hầm (DBKL-KC)

| Công việc | Đơn vị | Gốc / tham chiếu | Cách bóc |
|---|---|---|---|
| San sửa hố móng, giằng móng | m² | Tham chiếu bê tông lót | F, G = kích thước lót; J = `PRODUCT(F:I)`. O ghi diện tích. |
| Bê tông lót móng, đài, giằng B10 | m³ | Tham chiếu ván khuôn móng | F = `F<gốc>+0.1*2`, G = `G<gốc>+0.1*2` (lót rộng hơn đài 100 mỗi bên); H = 0.1. Mục riêng "Trừ cọc chiếm chỗ": C = `D800`, D = 0.8, E = −số cọc, H = 0.1, I = `PI()*D^2/4`. |
| Bê tông móng, đài, giằng B35 | m³ | Tham chiếu ván khuôn móng | F, G, H lấy từ ván khuôn. Trừ cọc chiếm chỗ H = 0.1 (cọc ngàm vào đài). |
| Ván khuôn bê tông lót | 100m² | Tham chiếu lót | J = `(F+G)*2*H+I*H` (thành lót). O = chu vi. |
| Ván khuôn móng, đài, giằng | 100m² | **Gốc** | `Đài cọc ĐC1A_SL=10`: E = `RIGHT(C,2)/1`; F = `=0.8+0.8`; H = chiều cao đài trừ phần lấn sàn (`=1.5-0.35`, đài vát `=(1.8+1.5)/2-0.35`). J = `(F+G)*2*H+I*H`. Dưới mỗi đài có các dòng `Trừ giao GM`: D = `50x80`, E = −số giao, H = `RIGHT(D,2)/100-0.35`, I = `LEFT(D,2)/100`. |
| Cốt thép móng, giằng, đài | tấn | Lấy từ DBKL-THÉP | Một dòng cho mỗi phần (B3, B2…): I = `'DBKL-THÉP 4.x'!AD<dòng>/1000`; M = BBNT vật liệu thép (`1-18/NOQ/CEN/THEP/BBNTVL`). |
| Đập đầu cọc D1000/D800 | cọc | Tham chiếu số cọc | E = `-E<dòng trừ cọc>`. **CĐT không thanh toán: F = 0.** |
| Bê tông lót sàn hầm B10 | m³ | Gốc | I = S CAD, H = 0.1. Trừ mương nước (F = chiều dài, G = bề rộng); cộng "Mương nước + vát mương". |
| Bê tông dầm sàn (sàn hầm) | m³ | Gốc | `Sàn Hs = 350mm`: H = 0.35, I = S CAD. Dòng trừ: lỗ mở vách thang máy, mương nước (`=(56.514-6*0.25*2)/2`), hố thu 1, hố thu 2. |
| Ván khuôn dầm sàn (sàn) | 100m² | Gốc riêng | Mỗi chiều dày sàn một dòng `Sàn Hs = 200mm`, I = S CAD (có thể `=1157.82-I<dòng>` để tách phần đã bóc). Thêm các dòng `Trừ cột vách chiếm chỗ` (I), `Thành lỗ mở H = 200mm` (F = chu vi, H = 0.2), `Trừ lỗ mở` (I), `Biên sàn lỗ mở 150mm` (F, H). |
| Ván khuôn dầm | 100m² | Gốc | `Dầm DXB3L.3.4_SL=1`, D = `30x50`, F = nhịp thông thủy, J = `(F*2*H)+(F*G)+(I*H)` (hai thành và đáy). Mục ghi F = `SUMPRODUCT(E,F)` để kiểm tổng chiều dài. L ghi trục. |
| Cốt thép dầm sàn | tấn | Lấy từ DBKL-THÉP | **Sàn mới đổ một phần**: E = tỷ lệ diện tích đã đổ, ví dụ `=(I987+I989)/SUM(I987:I990)`. Sang đợt sau đổ nốt thì nâng E lên 1. |
| Chống thấm mạch ngừng Waterbar | m | Gốc | Đài, hố thu: F, G = kích thước − lớp bảo vệ (`=(2.5+0.75+8.5+0.9)-0.235*2`), J = `(F+G)*2`. Vách: F = chiều dài. M = `1-2/NOQ/CEN/WATERBAR/BBNTVL`. |

## II. Cột, vách, dầm sàn thân (DBKL-KC)

Xem `SKILL.md` mục 5b. Tóm tắt:

| Công việc | Gốc / tham chiếu | Cách bóc |
|---|---|---|
| Ván khuôn cột (≤4 m và 4–8 m là hai công việc) | **Gốc** | `Vách P1_SL=4`, F, G = tiết diện, H = `cote trên − dày sàn − cote dưới`. J = `(F*2+G*2)*H+I*H`. Dưới mỗi cột là các dòng `Trừ giao dầm <tên>`. Ở hầm có thể bóc gộp theo chu vi: `Cột vách giao sàn Hs = 160mm` với I = tổng chu vi CAD, H = `=-16.5-0.16--20`. |
| Bê tông cột (B45/B40/B35) | Tham chiếu ván khuôn cột | Cột chữ L/T: dòng trừ không tên ngay dưới, E = `-E<dòng trên>`. |
| Ván khuôn vách (≤4 m, 4–8 m) | **Gốc** | `Vách ngoài`: F = các đoạn + hai đầu. `Vách trong` = ngoài − `0.3*4`. Trừ giao dầm. |
| Bê tông vách thang (B45/B40/B35) | Gốc riêng | `Vách 300`: F = tổng đoạn, G = dày. Thành vách khu vực cửa lấy theo mặt cắt. Trừ lỗ mở. |
| Bê tông vách biên (tường vây hầm) | Tham chiếu ván khuôn | `Vách WH2`, B ghi nhiều tờ `.../094/04, 22`. Trừ lỗ mở chiếm chỗ (lỗ neo): I = `PI()*(0.168)^2/4`. |
| Bê tông xà dầm, sàn B35 | **Gốc** (cho gờ, sàn môi) | Gờ: F = nhịp + `0.1*n`, cộng dòng đoạn qua cột `=10*0.35`. Sàn môi: theo mặt cắt, I = diện tích CAD, H = dày. |
| Ván khuôn xà dầm, sàn (≤4 m, 4–8 m) | Tham chiếu bê tông | Gờ: G = F, J = `(F+G)*H`. Sàn môi: I = diện tích. |
| Cầu thang (ván khuôn, thép, bê tông B20) | Bê tông là gốc | Bản thang, bậc (tam giác `0.175/2`), chiếu nghỉ, chiếu tới, dầm DT, cột C-TH. |
| Khoan cấy D10–D20 | Tham chiếu DBKL-KHÁC | `=‘DBKL-KHÁC’!C<dòng>`: mỗi dầm dẫn F = số lỗ. M = `NOQ/CEN/VLDV/KEO/001/BBNT`. **Đợt 9 đã về 0: hỏi trước khi trình lại.** |
| Cốt thép cột, vách | Lấy từ DBKL-THÉP | Tách riêng `Thép chờ Cột - vách hầm B3` (đợt đổ móng) với phần cột từng tầng. |

## III. Hoàn thiện thô (DBKL-HT)

Mục chia theo tầng (`7.3 Giằng tường tầng 12, 13, 14`, E = 3). Một mục gồm nhiều tầng thì cột N có mỗi tầng một mã BBNT. Q = `=RIGHT(B,2)+4` vì số tờ CAD lệch 4 so với số tờ hồ sơ; kiểm tra lại với bản vẽ mới.

| Công việc | Gốc / tham chiếu | Cách bóc |
|---|---|---|
| Ván khuôn lanh tô, bổ trụ (gồm giằng tường) | **Gốc** cho LT, GT | Giằng tường `GT-01 trục 2'-3/A`, D = `080x200`: F = chiều dài; G = mặt bên kia (`=F-0.08` khi một đầu áp cột, `=F` khi hai mặt bằng nhau, đoạn giữa hai tường `=0.6-0.08*2`); I = 0.08 (mặt đầu) khi có; H = `RIGHT(D,3)/1000`. J = `(F+G+I)*H`. Bổ trụ: theo `SKILL.md` mục 5. |
| Bê tông lanh tô, bổ trụ B20 | Tham chiếu ván khuôn | G, H tách từ D; J = `PRODUCT(F:I)`. |
| Cốt thép lanh tô, bổ trụ, giằng | Đếm theo tiết diện | Mỗi tiết diện một dòng: `GT-01`, D = `080x200`, E = `COUNTIF(D<vùng ván khuôn>, D)`, I = `'DBKL-THÉP LT-BT 4.7'!AD<dòng>` (kg/cấu kiện). Dòng công việc chia 1000. Q = `02, 44 - 46`. |
| Ván khuôn gờ chân tường (chân cơ) | Gốc | `Chân cơ tường 80x200mm`: F = tổng chiều dài CAD (layer ván khuôn chân cơ), H = 0.2 (tường 200x135: H = 0.135). Hai mặt đã gộp vào chiều dài CAD. |
| Bê tông gờ chân tường B7,5 | Gốc riêng | Cùng tên dòng, I = diện tích chân cơ trên mặt bằng CAD, H = chiều cao. |
| Xây tường ≤100 (gạch ống 80) | Gốc | Mục theo cote và chiều dày: `7. Xây tường tầng 12, 13, 14 (cote đáy dầm sàn)_Tường 80mm`, L = `Highlight màu …` (mỗi màu là một nhóm cote trên CAD), P = `SUM(O..)`. Chi tiết `Tường trục 1-2/A-B`: F = các đoạn, G = 0.08, H theo cote (`=17.45-0.16-13.95`; sàn hạ cote `=17.45-0.03-0.13-(13.95-0.03)`; dưới dầm `=17.45-0.45-13.95`). Ngay dưới mỗi đoạn là các dòng trừ: `Trừ chân cơ` (H = 0.2, I = chiều dài), `Trừ giao dầm` (H = `0.5-0.16`, I = bề rộng), `Trừ cửa 0930x2215` (H = `RIGHT(D,4)/1000+0.05`, I = `LEFT(D,4)/1000`), `Trừ LT-01` (H = 0.2, I = `0.2+rộng cửa+0.2`), `Trừ dầm gia cường giật cấp sàn`. Cuối công việc có mục `_Trừ tường xây gạch đặc 80mm`: I = `K<mục gạch đặc>/E`. |
| Xây tường ≤200 gạch ống câu gạch đặc | Gốc | Như trên, G = 0.2. Mục trừ gạch đặc 200. |
| Xây tường gạch đặc ≤200 | Gốc | Treo tường n hàng gạch: H = `=0.04*n+(n-1)*0.01`; mục `(vị trí treo tường 3 hàng gạch đặc)_Tường 200mm`. Gạch đặc 80 sàn môi và cạnh cửa theo layer riêng. |
| Trát tường trong 15 mm | Gốc | Mục `2. Trát tường trong nhà tầng 2_dày 15mm` (nhiều tầng: E = `=9-3+1`). Mục con theo căn: `Căn 2BR-A1 trục 1-2/A-B`, Q = `RIGHT(B,2)`. Chi tiết `Trát tường cao độ +2.650`: D = `+2650`, F = chiều dài từng mảng, H = `D/1000+0.05`. Mảng lên đến dầm/sàn ghi `+FULL`: H = `4-0.16` (chiều cao tầng − sàn), kèm `Trừ giao dầm` (G = chiều dài dầm, H = `0.5-0.16`). |
| Trát cạnh cửa 15 mm | Gốc | Mục `Trát tường cạnh cửa trong nhà tầng 3 - tầng 9_dày 15mm`. `Cửa D-01`, D = `0800x2200`: F = rộng, H = cao + 0.05, G = dày tường (0.08 hoặc 0.2). Cửa đi J = `(F+H*2)*G` (ba cạnh). Cửa sổ, vách kính J = `(F*2+H*2)*G` (bốn cạnh). |
| Trát tường trong 10 mm | Gốc | Như 15 mm nhưng H = `D/1000+0.08`. |
| Trát tường ngoài 20 mm | Gốc | Mục theo tầng (`5. Trát tường sàn môi tầng 8_dày 20mm`). Mục con theo trục (`Sàn môi trục 1-2/A`). `Trát bê tông cao độ +FULL`: H = cote sàn trên − cote sàn dưới (trừ dầm nếu có). `Trừ giao sàn môi`: G, H. |
| Trát cấu kiện bê tông trong nhà 15 mm | Gốc | Ví dụ sảnh thang máy: `Trát bê tông cao độ +2.750`, H = `D/1000+0.05`. `Trừ cửa SK-01`, `Trừ cửa VTM-01`: G = rộng, H = cao. |
| Trát cấu kiện bê tông ngoài nhà 20 mm | Gốc | `Trát bê tông vách`: F, H theo cote. `Trát bê tông dầm, chân cơ`: H cộng từng mặt (`=0.065+(0.39+0.1+0.015+0.53+0.035)+(0.19+0.09)`). |

## IV. Ngoại vi và khác (DBKL-KHÁC)

| Công việc | Cách bóc |
|---|---|
| San phẳng nền trước khi đổ lót (hố ga, tầng lọc) | F × G theo đáy. Tầng lọc: F = tổng chiều dài các đoạn − đầu chồng, G = 0.5. |
| Bê tông hố ga B15 | `Hố ga` (đáy): F = G = `0.2+0.6+0.2`, H = 0.2. `Thành hố ga`: F = `F*2+(G-0.2*2)*2` (chu vi tim), G = 0.2, H = cao. `Nắp hố ga`: H = 0.15. Ghi nhận ở đợt 6 chỉ được 70%. |
| Ván khuôn hố ga | Đáy F = `F*4`; `Thành ngoài` F = `F*4`; `Thành trong` F = `(1-0.2*2)*4`; nắp. |
| Đá 1x2 tầng lọc | F × 0.5 × 0.5; `Trừ ống D200`: I = `PI()*(0.2)^2/4`. |
| Ván khuôn gỗ đường dẫn lỗ khoan neo | `Dầm DN4.1_SL=2`, D = `80x80`. J = `(F*2*H)+(F*G)+(I*H)`. |
| Bê tông đường dẫn lỗ khoan neo B12,5 | Tham chiếu ván khuôn, J = `PRODUCT(F:I)`. Ghi nhận ở đợt 6 chỉ được 70%. |
| Xốp sàn môi EPS | Tham chiếu sàn môi DBKL-KC (`='DBKL-KC 4.7'!C5026`…), I = diện tích. M = `NOQ/CEN/VLDV/EPS/001/BBNT`. |
| Thuê cẩu thùng 17 tấn | Mỗi tháng một dòng `7. Tháng 06/2026`: F = số ca (`=(giờ máy+giờ thêm)/7`), J = `IF(F>15,"1",0)/1` (đủ 15 ca mới tính 1 tháng). M = `Đã có xác nhận PMU ký`: **chỉ trình tháng đã có PMU ký.** Đợt 6 bị loại 9 tháng vì thiếu xác nhận. |

## V. MEP (DBKL-MEP)

- Ống chờ uPVC D90, D60 xuyên sàn, ban công: đơn vị "hệ".
- Hộp gỗ chờ sàn 150x150: đơn vị "cái".
- Early Work (PL01), ống HDPE và uPVC: E = 1, F = mét dài, M = `1/NOQ/CEN/ONGNUOC/YCNTVL`.
- Đếm từ bản vẽ MEP; tách Block 4.6 (II.2) và 4.7 (II.3).

## VI. Kiểm tra trước khi giao

1. Mỗi mục có đủ: B bộ bản vẽ, L `Đợt N`, N mã BBNT đúng tầng, R/Q tên BV CAD.
2. Dòng tham chiếu không bị gõ đè số. Thêm cấu kiện mới thì thêm ở dòng gốc trước.
3. Tổng F ở dòng mục (`SUMPRODUCT`) khớp tổng chiều dài đo trên CAD theo layer.
4. Mỗi cột, vách, tường đều có dòng trừ giao dầm; mỗi đoạn tường có dòng trừ cửa, lanh tô, chân cơ.
5. Không còn `RIGHT(C,1)` cho SL ≥ 10. Không có số thập phân dấu phẩy trong tiết diện mà công thức tách bằng `RIGHT`/`LEFT` (`030x58,5`).
6. Hạng mục CĐT từng loại hoặc cắt (xem `SKILL.md` 5c): báo người dùng trước khi trình.
