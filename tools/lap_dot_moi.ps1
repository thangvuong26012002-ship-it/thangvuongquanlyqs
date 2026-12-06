<#
Tạo file hồ sơ thanh toán đợt mới từ file đợt trước (HĐ 333A), dùng Excel trên máy nên giữ nguyên định dạng, công thức.

  powershell -ExecutionPolicy Bypass -File lap_dot_moi.ps1 `
      -Truoc "...\Dot 9\HỒ SƠ THANH TOÁN ĐỢT 9.xlsx" -Dot 10 -Ra "...\Dot 10\HỒ SƠ THANH TOÁN ĐỢT 10.xlsx"

Làm:
  1. THKL cột E (lũy kế đến giai đoạn trước) = giá trị cột G của đợt trước, trừ các dòng có khối lượng được duyệt
     khác (tham số -Duyet).
  2. KLHT cột M (thành tiền lũy kế kỳ trước): đặt lại phần cộng/trừ làm tròn để khớp đúng cột O đợt trước.
  3. GTTT mục (i): thêm dòng "Thanh toán đợt <N-1>" = số được duyệt (-DaThanhToan), chưa có thì tạm lấy (k) đợt trước.
  4. Đổi số đợt ở COVER, GTTT và ngày "Cho giai đoạn từ ngày ... đến ngày ..." (mặc định lùi thêm 1 tháng).
  5. Kiểm tra: lũy kế kỳ trước = thực hiện đến cuối kỳ trước của file cũ; kỳ này = 0; đẳng thức GTTT đúng.
Không sửa file đợt trước. Chưa thêm khối lượng mới (DBKL): việc đó làm sau, trên file kết quả.

QUAN TRỌNG: file đợt trước thường là bản TRÌNH. Lịch sử HĐ 333A: số duyệt thấp hơn số trình hầu hết các đợt
(đợt 2 -364 tr, đợt 6 -1,19 tỷ, đợt 7 -636 tr), do bị cắt khối lượng (vd chỉ duyệt 70%, 90%) hoặc loại công việc.
Có bản Excel đã duyệt thì dùng nó làm -Truoc. Không có thì nhập:
  -DaThanhToan <số tiền>   số tiền đợt trước được duyệt thanh toán
  -Duyet <file.csv>        các dòng THKL bị cắt, mỗi dòng "<dòng THKL>;<khối lượng lũy kế được duyệt>" (UTF-8)
#>
param(
  [Parameter(Mandatory)] [string]$Truoc,
  [Parameter(Mandatory)] [int]$Dot,
  [Parameter(Mandatory)] [string]$Ra,
  [string]$TuNgay,
  [string]$DenNgay,
  [double]$DaThanhToan = -1,
  [string]$Duyet
)
$kldDuyet = @{}
if ($Duyet) {
  foreach ($dongCsv in [IO.File]::ReadAllLines((Resolve-Path -LiteralPath $Duyet).Path, [Text.Encoding]::UTF8)) {
    if ($dongCsv -match '^\s*(\d+)\s*[;,\t]\s*([-\d.]+)') { $kldDuyet[[int]$Matches[1]] = [double]::Parse($Matches[2], [Globalization.CultureInfo]::InvariantCulture) }
  }
}
$ErrorActionPreference = 'Stop'
if (-not (Test-Path -LiteralPath $Truoc)) { throw "Không thấy file đợt trước: $Truoc" }
if (Test-Path -LiteralPath $Ra) { throw "File kết quả đã có, không ghi đè: $Ra" }
New-Item -ItemType Directory -Force -Path (Split-Path $Ra) | Out-Null
Copy-Item -LiteralPath $Truoc -Destination $Ra

$log = New-Object System.Collections.Generic.List[string]
function Ghi($s) { $log.Add($s); Write-Host $s }
$vi = [Globalization.CultureInfo]::GetCultureInfo('vi-VN')

$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false; $x.ScreenUpdating = $false
try {
  $wb = $x.Workbooks.Open((Resolve-Path -LiteralPath $Ra).Path)
  $x.Calculation = -4135   # thủ công trong lúc sửa
  $thkl = $wb.Worksheets.Item('THKL'); $klht = $wb.Worksheets.Item('KLHT'); $gttt = $wb.Worksheets.Item('GTTT')

  # ---- số liệu đợt trước
  $cu = @{ k = $gttt.Range('C67').Value2; c = $gttt.Range('C15').Value2; i = $gttt.Range('C32').Value2; j = $gttt.Range('C43').Value2 }
  Ghi ("Đợt trước: thực hiện đến cuối kỳ (c) = {0:N0}; thanh toán lần này (k) = {1:N0}" -f $cu.c, $cu.k)

  # ---- 1. THKL: E = G
  $n = $thkl.UsedRange.Row + $thkl.UsedRange.Rows.Count - 1
  $fE = $thkl.Range("E1:E$n").Formula; $fG = $thkl.Range("G1:G$n").Formula; $vG = $thkl.Range("G1:G$n").Value2
  $soDong = 0
  for ($r = 15; $r -le $n; $r++) {
    if (([string]$fG[$r, 1]).StartsWith('=') -and -not ([string]$fE[$r, 1]).StartsWith('=')) {
      if ($kldDuyet.ContainsKey($r)) {
        $thkl.Cells($r, 5).Value2 = $kldDuyet[$r]
        Ghi ("THKL dòng {0}: dùng KL được duyệt {1} thay cho KL trình {2} ({3})" -f $r, $kldDuyet[$r], $vG[$r, 1], ([string]$thkl.Cells($r, 2).Value2).Substring(0, [Math]::Min(50, ([string]$thkl.Cells($r, 2).Value2).Length)))
      } else { $thkl.Cells($r, 5).Value2 = $vG[$r, 1] }
      $soDong++
    }
  }
  foreach ($r in $kldDuyet.Keys) { if ($r -lt 15 -or $r -gt $n -or -not ([string]$fG[$r, 1]).StartsWith('=')) { throw "-Duyet: dòng THKL $r không phải dòng công việc" } }
  Ghi "THKL: chuyển lũy kế cột G sang cột E cho $soDong dòng ($($kldDuyet.Count) dòng theo số duyệt)."

  # ---- 2. KLHT: M khớp O cũ
  $m = $klht.UsedRange.Row + $klht.UsedRange.Rows.Count - 1
  $fM = $klht.Range("M1:M$m").Formula; $vO = $klht.Range("O1:O$m").Value2
  $dongM = @{}
  for ($r = 15; $r -le $m; $r++) {
    $f = [string]$fM[$r, 1]
    if ($f -match '^(=ROUND\(J(\d+)\*H\2(\*[\d.]+)?,0\))([+-]\d+)?$') {
      $dongM[$r] = $Matches[1]; $klht.Cells($r, 13).Formula = $Matches[1]
    }
  }
  $x.CalculateFull()
  $vM = $klht.Range("M1:M$m").Value2; $fJ = $klht.Range("J1:J$m").Formula; $chinh = @()
  foreach ($r in $dongM.Keys) {
    # dòng có KL theo số duyệt: thành tiền kỳ trước tính lại từ KL duyệt, không ép khớp số trình
    if ([string]$fJ[$r, 1] -match '^=THKL!E(\d+)$' -and $kldDuyet.ContainsKey([int]$Matches[1])) { continue }
    $d = [double]$vO[$r, 1] - [double]$vM[$r, 1]
    if ([math]::Abs($d) -gt 5) { Ghi ("  [CẦN XEM] KLHT M{0}: lệch {1:N0} đ so với đợt trước, quá lớn để là sai số làm tròn, không tự chỉnh" -f $r, $d); continue }
    if ($d -ne 0) { $klht.Cells($r, 13).Formula = $dongM[$r] + ('{0:+0;-0}' -f $d); $chinh += "M$r ($('{0:+0;-0}' -f $d))" }
  }
  Ghi ("KLHT: {0} ô thành tiền lũy kế kỳ trước; chỉnh làm tròn để khớp đợt trước ở {1} ô: {2}" -f $dongM.Count, $chinh.Count, ($chinh -join ', '))

  # ---- 3. GTTT (i): thêm dòng thanh toán đợt trước
  $dau = 33; $cuoi = 42
  $f32 = [string]$gttt.Range('C32').Formula
  if ($f32 -match 'C(\d+):C(\d+)') { $dau = [int]$Matches[1]; $cuoi = [int]$Matches[2] }
  $trong = $null
  for ($r = $dau; $r -le $cuoi; $r++) {
    if ([string]$gttt.Cells($r, 2).Value2 -eq '' -and [string]$gttt.Cells($r, 3).Formula -eq '') { $trong = $r; break }
  }
  if (-not $trong) {
    $gttt.Rows($cuoi).Insert(); $gttt.Rows($cuoi - 1).Copy($gttt.Rows($cuoi)) | Out-Null
    $gttt.Cells($cuoi, 2).Value2 = $null; $gttt.Cells($cuoi, 3).Value2 = $null; $trong = $cuoi
    Ghi "GTTT: hết dòng trống ở mục (i), đã chèn thêm 1 dòng."
  }
  $tamTinh = $DaThanhToan -lt 0
  $soTT = $(if ($tamTinh) { $cu.k } else { $DaThanhToan })
  $gttt.Cells($trong, 2).Value2 = "Thanh toán đợt $($Dot - 1)"
  $gttt.Cells($trong, 3).Value2 = $soTT
  Ghi ("GTTT: thêm dòng {0} ""Thanh toán đợt {1}"" = {2:N0}{3}" -f $trong, ($Dot - 1), $soTT, $(if ($tamTinh) { ' (TẠM lấy số trình (k), chưa có số duyệt)' } else { " (số duyệt; số trình là $('{0:N0}' -f $cu.k))" }))

  # ---- 4. Số đợt và ngày
  $so = '{0:00}' -f $Dot
  $cover = $wb.Worksheets.Item('COVER')
  # Dùng Range.Replace của Excel: gán .Value2 = chuỗi ở bước này bị lỗi "Specified cast is not valid"
  function DoiChu($o, $cu, $moi) { if ($cu -ne $moi) { [void]$o.Replace($cu, $moi, 2) } }
  $b11 = [string]$cover.Range('B11').Value2
  if ($b11 -match 'ĐỢT\s*\d+') { DoiChu $cover.Range('B11') $Matches[0] "ĐỢT $so" }
  $d7 = [string]$gttt.Range('D7').Value2
  if ($d7 -match 'giai đoạn:\s*\d+') { DoiChu $gttt.Range('D7') $Matches[0] "giai đoạn: $so" }
  $a9 = [string]$gttt.Range('A9').Value2
  if ($a9 -match 'từ ngày (\d{1,2}/\d{1,2}/\d{4}) đến ngày (\d{1,2}/\d{1,2}/\d{4})') {
    $cuTu = $Matches[1]; $cuDen = $Matches[2]
    if (-not $TuNgay) { $TuNgay = ([datetime]::ParseExact($cuTu, 'd/M/yyyy', $vi)).AddMonths(1).ToString('dd/MM/yyyy') }
    if (-not $DenNgay) { $DenNgay = ([datetime]::ParseExact($cuDen, 'd/M/yyyy', $vi)).AddMonths(1).ToString('dd/MM/yyyy') }
    DoiChu $gttt.Range('A9') "từ ngày $cuTu đến ngày $cuDen" "từ ngày $TuNgay đến ngày $DenNgay"
  }
  if ([string]$cover.Range('B11').Value2 -notmatch "ĐỢT $so" -or [string]$gttt.Range('D7').Value2 -notmatch "giai đoạn: $so") {
    throw "Không đổi được số đợt ở COVER!B11 hoặc GTTT!D7"
  }
  Ghi "Đổi số đợt thành $so; giai đoạn từ $TuNgay đến $DenNgay."

  # ---- 5. Sửa công thức phụ thuộc dấu thập phân của máy
  # Tiết diện ghi "030x58,5" + công thức =RIGHT(D,4)/100 chỉ đúng trên máy dùng dấu phẩy thập phân;
  # máy dùng dấu chấm sẽ ra #VALUE!. Bọc NUMBERVALUE(...,",",".") cho kết quả như nhau trên mọi máy.
  $x.Calculation = -4105; $x.CalculateFull()
  $daSua = @()
  foreach ($ws in $wb.Worksheets) {
    $loi = $null
    try { $loi = $ws.UsedRange.SpecialCells(-4123, 16) } catch { continue }   # công thức đang ra lỗi
    foreach ($o in $loi.Cells) {
      $f = [string]$o.Formula
      $g = [regex]::Replace($f, '(?<![A-Z])((LEFT|RIGHT|MID)\((\$?D\$?\d+),[^()]*\))', {
          param($mm)
          if ([string]$ws.Range($mm.Groups[3].Value.Replace('$', '')).Value2 -match ',') { "NUMBERVALUE($($mm.Groups[1].Value),"","",""."")" } else { $mm.Value }
        })
      if ($g -ne $f) { $o.Formula = $g; $daSua += "'$($ws.Name)'!$($o.Address($false, $false))" }
    }
  }
  if ($daSua.Count) {
    $x.CalculateFull()
    Ghi ("Sửa {0} công thức đọc số có dấu phẩy thập phân (máy khác dấu thập phân sẽ ra #VALUE!): {1}" -f $daSua.Count, ($daSua -join ', '))
  }
  $conLoi = @()
  foreach ($ten in 'GTTT', 'KLHT', 'THKL') {
    try { foreach ($o in $wb.Worksheets.Item($ten).UsedRange.SpecialCells(-4123, 16).Cells) { $conLoi += "$ten!$($o.Address($false, $false)) $($o.Text)" } } catch {}
  }

  # ---- 6. Kiểm tra
  $moi = @{ e = $gttt.Range('C17').Value2; d = $gttt.Range('C16').Value2; i = $gttt.Range('C32').Value2; dang = $gttt.Range('F32').Value2 }
  $ok = $true
  function KiemTra($ten, $dat) { if ($dat) { Ghi "  [ĐẠT] $ten" } else { Ghi "  [LỖI] $ten"; $script:ok = $false } }
  Ghi "Kiểm tra:"
  if ($kldDuyet.Count) {
    Ghi ("  [THÔNG TIN] Lũy kế đến cuối kỳ trước (e) = {0:N0}; số trình đợt trước (c) = {1:N0}; giảm {2:N0} do khối lượng duyệt" -f $moi.e, $cu.c, ($cu.c - $moi.e))
    KiemTra ("Giá trị thực hiện kỳ này (d) = {0:N0} (= phần bị cắt, sẽ được trình lại nếu bổ sung đủ hồ sơ)" -f $moi.d) ([math]::Abs($moi.d - ($cu.c - $moi.e)) -lt 0.5)
  } else {
    KiemTra ("Lũy kế đến cuối kỳ trước (e) = {0:N0} khớp thực hiện đến cuối kỳ của đợt trước" -f $moi.e) ([math]::Abs($moi.e - $cu.c) -lt 0.5)
    KiemTra ("Giá trị thực hiện kỳ này (d) = {0:N0} (chưa nhập khối lượng mới nên phải bằng 0)" -f $moi.d) ([math]::Abs($moi.d) -lt 0.5)
  }
  KiemTra ("Đã thanh toán (i) tăng đúng bằng số thanh toán đợt trước: {0:N0}" -f $moi.i) ([math]::Abs($moi.i - $cu.i - $soTT) -lt 0.5)
  KiemTra "Đẳng thức (g)+(h)+(i)+(j)+(k) = (f) ở ô GTTT!F32" ($moi.dang -eq $true)
  KiemTra ("Không còn ô lỗi ở GTTT, KLHT, THKL" + $(if ($conLoi) { ": " + ($conLoi -join ', ') } else { '' })) ($conLoi.Count -eq 0)

  $wb.Save()
  $wb.Close($false)
} catch {
  Ghi "LỖI: $($_.Exception.Message)"; Ghi $_.InvocationInfo.PositionMessage
  try { $wb.Close($false) } catch {}
  Remove-Item -LiteralPath $Ra -ErrorAction SilentlyContinue
  throw
} finally {
  $x.ScreenUpdating = $true; $x.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}
if ($tamTinh -and -not $kldDuyet.Count) {
  Ghi "[CẦN XÁC NHẬN] Đang dùng SỐ TRÌNH của đợt trước làm lũy kế kỳ trước và số đã thanh toán. Đợt nào CĐT cũng có thể cắt"
  Ghi "  (đợt 2: -364 tr, đợt 6: -1,19 tỷ, đợt 7: -636 tr). Khi có số duyệt, chạy lại với -DaThanhToan và -Duyet, hoặc dùng bản Excel đã duyệt làm -Truoc."
}
Ghi "Nhắc: các khoản khấu trừ mới của đợt này (TBP phạt, thiếu HSPL/HSCL) ở GTTT mục (j) chưa nhập."
Ghi "Đã lưu: $Ra"
[IO.File]::WriteAllLines(($Ra -replace '\.xlsx$', ' - kiem tra chuyen dot.txt'), $log, (New-Object Text.UTF8Encoding $true))
if (-not $ok) { exit 3 }
