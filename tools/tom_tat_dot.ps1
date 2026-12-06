<#
Tóm tắt một file hồ sơ thanh toán (HĐ 333A): các công việc có khối lượng kỳ này, giá trị, các số GTTT, ô lỗi.
  powershell -ExecutionPolicy Bypass -File tom_tat_dot.ps1 -File "HỒ SƠ THANH TOÁN ĐỢT 10.xlsx"
Ghi thêm file "<tên file> - tom tat.txt" cạnh file Excel. Không sửa file Excel.
#>
param([Parameter(Mandatory)] [string]$File)
$ErrorActionPreference = 'Stop'
$out = New-Object System.Collections.Generic.List[string]
function Ghi($s) { $out.Add($s); Write-Host $s }
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
try {
  $wb = $x.Workbooks.Open((Resolve-Path -LiteralPath $File).Path, 0, $true)
  $x.CalculateFull()
  $g = $wb.Worksheets.Item('GTTT'); $th = $wb.Worksheets.Item('THKL'); $kl = $wb.Worksheets.Item('KLHT')
  Ghi ("{0} — {1}" -f $g.Range('D7').Value2, $g.Range('A9').Value2)
  Ghi ''
  Ghi 'CÔNG VIỆC CÓ KHỐI LƯỢNG KỲ NÀY'
  $n = $th.UsedRange.Row + $th.UsedRange.Rows.Count - 1
  $aB = $th.Range("B1:B$n").Value2; $aC = $th.Range("C1:C$n").Value2; $aF = $th.Range("F1:F$n").Value2; $aG = $th.Range("G1:G$n").Value2
  $Nk = $kl.Range("N1:N$n").Value2; $Ck = $kl.Range("C1:C$n").Value2
  $tong = 0; $soCv = 0; $am = @()
  for ($r = 15; $r -le $n; $r++) {
    $f = $aF[$r, 1]
    if ($f -is [double] -and [math]::Abs($f) -gt 1e-12) {
      $soCv++; $ten = [string]$aB[$r, 1]; if ($ten.Length -gt 90) { $ten = $ten.Substring(0, 87) + '...' }
      $tien = $(if ([string]$Ck[$r, 1] -eq [string]$aB[$r, 1]) { $Nk[$r, 1] } else { $null })
      Ghi ("  THKL dòng {0}: {1}`n      kỳ này {2:N3} {3}  | lũy kế {4:N3}  | giá trị kỳ này {5}" -f $r, $ten, $f, $aC[$r, 1], $aG[$r, 1], $(if ($null -ne $tien) { '{0:N0} đ' -f $tien } else { '(KLHT khác dòng, xem KLHT)' }))
      if ($f -lt 0) { $am += $r }
    }
  }
  if (-not $soCv) { Ghi '  (chưa có công việc nào)' }
  Ghi ''
  Ghi 'GIÁ TRỊ (GTTT)'
  foreach ($a in @(@('C15', '(c) Thực hiện đến cuối kỳ này'), @('C16', '(d) Thực hiện kỳ này'), @('C17', '(e) Lũy kế đến cuối kỳ trước'),
                   @('C20', '(g) Giữ lại 10%'), @('C21', '(h) Hoàn trả tạm ứng'), @('C32', '(i) Đã thanh toán'), @('C43', '(j) Khấu trừ khác'),
                   @('C67', '(k) THANH TOÁN LẦN NÀY'))) {
    Ghi ("  {0,-34} {1,22:N0}" -f $a[1], $g.Range($a[0]).Value2)
  }
  Ghi ("  Bằng chữ: {0}" -f ([string]$g.Range('B68').Value2).Trim())
  Ghi ''
  Ghi 'KIỂM TRA'
  Ghi ("  Đẳng thức GTTT!F32: {0}" -f $(if ($g.Range('F32').Value2 -eq $true) { 'đúng' } else { 'SAI' }))
  if ($am) { Ghi ("  Có khối lượng kỳ này ÂM ở THKL dòng: {0} (lũy kế giảm so với đợt trước, cần giải thích)" -f ($am -join ', ')) }
  $loi = @()
  foreach ($ten in 'GTTT', 'KLHT', 'THKL') { try { foreach ($o in $wb.Worksheets.Item($ten).UsedRange.SpecialCells(-4123, 16).Cells) { $loi += "$ten!$($o.Address($false,$false))" } } catch {} }
  Ghi ("  Ô lỗi ở GTTT/KLHT/THKL: {0}" -f $(if ($loi) { $loi -join ', ' } else { 'không có' }))
  $wb.Close($false)
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
[IO.File]::WriteAllLines(($File -replace '\.xlsx$', ' - tom tat.txt'), $out, (New-Object Text.UTF8Encoding $true))
