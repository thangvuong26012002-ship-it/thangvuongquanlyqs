<#
Chèn các dòng bóc khối lượng mới vào cuối một công việc trong sheet DBKL, dùng Excel trên máy.
Giữ định dạng (chép từ dòng mẫu), nới vùng SUBTOTAL của dòng công việc để THKL tự cập nhật.

  powershell -ExecutionPolicy Bypass -File ghi_dbkl.ps1 -File "HỒ SƠ THANH TOÁN ĐỢT 10.xlsx" -Json dong-moi.json

dong-moi.json (UTF-8):
{
  "sheet": "DBKL-HT 4.7",
  "dongCongViec": 14,            // dòng công việc (cột A = TT, J/K = SUBTOTAL(9, ...))
  "mauMuc": 15,                  // dòng mục có sẵn để chép định dạng
  "mauChiTiet": 16,              // dòng chi tiết có sẵn để chép định dạng
  "chenSau": 120,                // (tùy chọn) chèn ngay sau dòng này, để đặt cạnh mục cùng tầng; bỏ trống = cuối công việc
  "dong": [
    { "loai": "muc", "o": { "B": "HS/CEN/SD/HT/003", "C": "3.1 Bổ trụ tầng 8", "D": "Số tầng", "E": 1,
                            "J": "=SUBTOTAL(9,J{r+1}:J{cuoi})", "K": "=SUBTOTAL(9,K{r+1}:K{cuoi})", "L": "Đợt 10" } },
    { "loai": "ct",  "o": { "B": "HS/CEN/SD/HT/003/08", "C": "BT TR1 trục 1-2/A-B", "D": "080x100", "E": 1,
                            "F": "=LEFT(D{r},3)/1000", "J": "=PRODUCT(F{r}:I{r})", "K": "=E{r}*J{r}*$E${muc}" } }
  ]
}
Ký hiệu trong công thức: {r} dòng hiện tại, {r+1} {r-1} ..., {muc} dòng mục gần nhất phía trên,
{cuoi} dòng cuối của khối mục đó, {cv} dòng công việc. Giá trị không bắt đầu bằng "=" được ghi như chữ/số.
Không ghi đè file: ghi thẳng vào -File (là file đợt mới đã tạo bằng lap_dot_moi.ps1).
#>
param(
  [Parameter(Mandatory)] [string]$File,
  [Parameter(Mandatory)] [string]$Json,
  [switch]$ThuTruoc   # chỉ in ra vị trí sẽ chèn, không ghi
)
$ErrorActionPreference = 'Stop'
$cfg = [IO.File]::ReadAllText((Resolve-Path -LiteralPath $Json).Path, [Text.Encoding]::UTF8) |
       ForEach-Object { $_ -replace '(?m)^\s*//.*$', '' -replace '(?<=[,{\[\s])//[^\r\n]*', '' } | ConvertFrom-Json
$ds = @($cfg.dong); $soDong = $ds.Count
if (-not $soDong) { throw 'JSON không có dòng nào' }

$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false; $x.ScreenUpdating = $false
try {
  $wb = $x.Workbooks.Open((Resolve-Path -LiteralPath $File).Path)
  $x.Calculation = -4135
  $ws = $wb.Worksheets.Item([string]$cfg.sheet)
  $cv = [int]$cfg.dongCongViec
  $fK = [string]$ws.Cells($cv, 11).Formula
  if ($fK -notmatch 'SUBTOTAL\(9,K(\d+):K(\d+)\)') { throw "Dòng $cv cột K không phải SUBTOTAL(9,K..:K..): $fK" }
  $dau = [int]$Matches[1]; $cuoiCu = [int]$Matches[2]
  # chèn sau dòng cuối có dữ liệu trong vùng (giữ các dòng trống đệm ở cuối vùng nằm dưới dòng mới)
  $chen = $dau
  if ($cfg.chenSau) {
    $chen = [int]$cfg.chenSau + 1
    if ($chen -lt $dau -or $chen -gt $cuoiCu + 1) { throw "chenSau = $($cfg.chenSau) nằm ngoài vùng công việc $dau-$cuoiCu" }
  } else {
    for ($r = $cuoiCu; $r -ge $dau; $r--) { if ($x.WorksheetFunction.CountA($ws.Rows($r)) -gt 0) { $chen = $r + 1; break } }
  }
  Write-Host ("Công việc dòng {0}: ""{1}"" vùng {2}-{3}; chèn {4} dòng từ dòng {5}" -f $cv, $ws.Cells($cv, 3).Value2, $dau, $cuoiCu, $soDong, $chen)
  if ($ThuTruoc) { $wb.Close($false); return }

  $mauMuc = [int]$cfg.mauMuc; $mauCt = [int]$cfg.mauChiTiet
  $ws.Range("$($chen):$($chen + $soDong - 1)").EntireRow.Insert() | Out-Null
  if ($mauMuc -ge $chen) { $mauMuc += $soDong }; if ($mauCt -ge $chen) { $mauCt += $soDong }

  # vị trí từng dòng, dòng mục và dòng cuối khối mục
  $hang = @(); $muc = $cv; $dsMuc = @()
  for ($i = 0; $i -lt $soDong; $i++) {
    $r = $chen + $i
    if ($ds[$i].loai -eq 'muc') { $muc = $r; $dsMuc += $r }
    $hang += [pscustomobject]@{ r = $r; muc = $muc }
  }
  $cuoiCua = @{}
  for ($k = 0; $k -lt $dsMuc.Count; $k++) { $cuoiCua[$dsMuc[$k]] = $(if ($k + 1 -lt $dsMuc.Count) { $dsMuc[$k + 1] - 1 } else { $chen + $soDong - 1 }) }

  for ($i = 0; $i -lt $soDong; $i++) {
    $r = $hang[$i].r; $m = $hang[$i].muc
    $cuoi = $(if ($cuoiCua.ContainsKey($m)) { $cuoiCua[$m] } else { $chen + $soDong - 1 })
    $mau = $(if ($ds[$i].loai -eq 'muc') { $mauMuc } else { $mauCt })
    $ws.Rows($mau).Copy() | Out-Null; $ws.Rows($r).PasteSpecial(-4122) | Out-Null   # chỉ định dạng
    foreach ($p in $ds[$i].o.PSObject.Properties) {
      $v = $p.Value
      if ($v -is [string]) {
        $v = [regex]::Replace($v, '\{(r|muc|cuoi|cv)([+-]\d+)?\}', {
            param($mm)
            $goc = switch ($mm.Groups[1].Value) { 'r' { $r } 'muc' { $m } 'cuoi' { $cuoi } 'cv' { $cv } }
            [string]($goc + $(if ($mm.Groups[2].Success) { [int]$mm.Groups[2].Value } else { 0 })) })
        if ($v.StartsWith('=')) { $ws.Range("$($p.Name)$r").Formula = $v } else { $ws.Range("$($p.Name)$r").Value2 = [string]$v }
      } elseif ($null -ne $v) { $ws.Range("$($p.Name)$r").Value2 = [double]$v }
    }
  }

  # nới vùng SUBTOTAL của dòng công việc nếu dòng chèn nằm ngoài vùng
  $cuoiMoi = $chen + $soDong - 1
  for ($c = 1; $c -le 18; $c++) {
    $f = [string]$ws.Cells($cv, $c).Formula
    if ($f -match 'SUBTOTAL\(9,([A-Z]+)(\d+):([A-Z]+)(\d+)\)' -and [int]$Matches[4] -lt $cuoiMoi) {
      $ws.Cells($cv, $c).Formula = $f -replace "SUBTOTAL\(9,$($Matches[1])$($Matches[2]):$($Matches[3])$($Matches[4])\)", "SUBTOTAL(9,$($Matches[1])$($Matches[2]):$($Matches[3])$cuoiMoi)"
    }
  }

  $x.Calculation = -4105; $x.CalculateFull()
  $loi = @()
  for ($r = $chen; $r -le $cuoiMoi; $r++) { for ($c = 1; $c -le 18; $c++) { $t = [string]$ws.Cells($r, $c).Text; if ($t.StartsWith('#')) { $loi += $ws.Cells($r, $c).Address($false, $false) + " $t" } } }
  Write-Host ("Đã chèn dòng {0}-{1}. Công việc dòng {2}: KL toàn bộ K = {3}" -f $chen, $cuoiMoi, $cv, $ws.Cells($cv, 11).Text.Trim())
  if ($loi) { Write-Host ("CÓ Ô LỖI: " + ($loi -join ', ')) }
  $wb.Save(); $wb.Close($false)
  if ($loi) { exit 3 }
} finally {
  $x.ScreenUpdating = $true; $x.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}
