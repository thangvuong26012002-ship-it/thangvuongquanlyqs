<#
Tạo file hồ sơ thanh toán đợt mới từ file đợt trước (HĐ 333A), dùng Excel trên máy nên giữ nguyên định dạng, công thức.

  powershell -ExecutionPolicy Bypass -File lap_dot_moi.ps1 `
      -Truoc "...\Dot 9\HỒ SƠ THANH TOÁN ĐỢT 9.xlsx" -Dot 10 -Ra "...\Dot 10\HỒ SƠ THANH TOÁN ĐỢT 10.xlsx"

Làm:
  1. THKL cột E (lũy kế đến giai đoạn trước) = giá trị cột G của đợt trước.
  2. KLHT cột M (thành tiền lũy kế kỳ trước): đặt lại phần cộng/trừ làm tròn để khớp đúng cột O đợt trước.
  3. GTTT mục (i): thêm dòng "Thanh toán đợt <N-1>" = giá trị thanh toán lần này (k) của đợt trước.
  4. Đổi số đợt ở COVER, GTTT và ngày "Cho giai đoạn từ ngày ... đến ngày ..." (mặc định lùi thêm 1 tháng).
  5. Kiểm tra: lũy kế kỳ trước = thực hiện đến cuối kỳ trước của file cũ; kỳ này = 0; đẳng thức GTTT đúng.
Không sửa file đợt trước. Chưa thêm khối lượng mới (DBKL): việc đó làm sau, trên file kết quả.
#>
param(
  [Parameter(Mandatory)] [string]$Truoc,
  [Parameter(Mandatory)] [int]$Dot,
  [Parameter(Mandatory)] [string]$Ra,
  [string]$TuNgay,
  [string]$DenNgay
)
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
      $thkl.Cells($r, 5).Value2 = $vG[$r, 1]; $soDong++
    }
  }
  Ghi "THKL: chuyển lũy kế cột G sang cột E cho $soDong dòng."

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
  $vM = $klht.Range("M1:M$m").Value2; $chinh = @()
  foreach ($r in $dongM.Keys) {
    $d = [double]$vO[$r, 1] - [double]$vM[$r, 1]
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
  $gttt.Cells($trong, 2).Value2 = "Thanh toán đợt $($Dot - 1)"
  $gttt.Cells($trong, 3).Value2 = $cu.k
  Ghi ("GTTT: thêm dòng {0} ""Thanh toán đợt {1}"" = {2:N0}" -f $trong, ($Dot - 1), $cu.k)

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
  KiemTra ("Lũy kế đến cuối kỳ trước (e) = {0:N0} khớp thực hiện đến cuối kỳ của đợt trước" -f $moi.e) ([math]::Abs($moi.e - $cu.c) -lt 0.5)
  KiemTra ("Giá trị thực hiện kỳ này (d) = {0:N0} (chưa nhập khối lượng mới nên phải bằng 0)" -f $moi.d) ([math]::Abs($moi.d) -lt 0.5)
  KiemTra ("Đã thanh toán (i) tăng đúng bằng (k) đợt trước: {0:N0}" -f $moi.i) ([math]::Abs($moi.i - $cu.i - $cu.k) -lt 0.5)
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
Ghi "Nhắc: các khoản khấu trừ mới của đợt này (TBP phạt, thiếu HSPL/HSCL) ở GTTT mục (j) chưa nhập."
Ghi "Đã lưu: $Ra"
[IO.File]::WriteAllLines(($Ra -replace '\.xlsx$', ' - kiem tra chuyen dot.txt'), $log, (New-Object Text.UTF8Encoding $true))
if (-not $ok) { exit 3 }
