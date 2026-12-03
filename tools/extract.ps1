param([string]$dump, [string]$outFile)
function Clean([string]$s) { if ($null -eq $s) { return '' }; return (($s -replace '\s+', ' ').Trim()) }
function Parse-Line([string]$line) {
  $h = [ordered]@{}
  foreach ($part in ($line -split ' \| ')) {
    if ($part -match '^([A-Z]+)(\d+)=(.*)$') { $h[$matches[1]] = $matches[3] }
  }
  return $h
}
function Pretty-Prov([string]$p) {
  $p = Clean $p
  if ($p -eq 'QUẢNG BÌNH') { return 'Tỉnh Quảng Bình' }
  return $p
}
# --- agencies 900 / 901 / noi tinh
$agencies = New-Object System.Collections.Generic.List[object]
$codes = New-Object System.Collections.Generic.List[object]
foreach ($pair in @(@('s01b.txt', '901'), @('s02.txt', '900'))) {
  $lines = Get-Content -Encoding UTF8 (Join-Path $dump $pair[0])
  foreach ($ln in $lines | Select-Object -Skip 3) {
    $c = Parse-Line $ln
    $name = Clean $c['A']; $addr = Clean $c['B']
    if (-not $name -and -not $addr) { continue }
    if ($name -match '^(?i)md\d+vn$') { $codes.Add([ordered]@{ c = $name.ToUpper(); r = $pair[1]; n = '' }); continue }
    $m = [regex]::Match($name, '(?i)^(md\d+vn)\s+(.*)$')
    if ($m.Success) { $codes.Add([ordered]@{ c = $m.Groups[1].Value.ToUpper(); r = $pair[1]; n = $m.Groups[2].Value }); $name = $m.Groups[2].Value }
    foreach ($mm in [regex]::Matches($addr, '(?i)md\d+vn')) { $codes.Add([ordered]@{ c = $mm.Value.ToUpper(); r = $pair[1]; n = $name }) }
    $agencies.Add([ordered]@{ n = $name; a = $addr; r = $pair[1]; g = $pair[1] })
  }
}
$lines = Get-Content -Encoding UTF8 (Join-Path $dump 's03.txt')
foreach ($ln in $lines) {
  $c = Parse-Line $ln
  $route = Clean $c['A']; $name = Clean $c['B']; $addr = Clean $c['C']
  if (-not $route -or -not $name -or $route -eq 'Đường thư') { continue }
  if ($addr -match '^(?i)md\d+vn$') { $codes.Add([ordered]@{ c = $addr.ToUpper(); r = $route; n = $name }); $addr = '' }
  $agencies.Add([ordered]@{ n = $name; a = $addr; r = $route; g = 'nt' })
}
# Quang Tri notes on Quang Binh sheet
$agencies.Add([ordered]@{ n = 'Công an tỉnh Quảng Trị'; a = '22 Trần Hưng Đạo, P. Đông Hà, Quảng Trị'; r = 'HNLT'; g = 'qt' })
$agencies.Add([ordered]@{ n = 'Phòng Cảnh sát giao thông tỉnh Quảng Trị'; a = '577 Lý Thường Kiệt, P. Đồng Thuận, Quảng Trị'; r = 'HNLT'; g = 'qt' })
$codes.Add([ordered]@{ c = 'MD902441963VN'; r = 'HNLT'; n = 'Công an tỉnh Quảng Trị' })
$codes.Add([ordered]@{ c = 'MD902441977VN'; r = 'HNLT'; n = 'Phòng Cảnh sát giao thông tỉnh Quảng Trị' })
# Sheet1 (codes without route)
$lines = Get-Content -Encoding UTF8 (Join-Path $dump 's29.txt')
foreach ($ln in $lines) { $c = Parse-Line $ln; if ($c['A']) { $codes.Add([ordered]@{ c = (Clean $c['A']).ToUpper(); r = ''; n = (Clean $c['C']) }) } }

# --- wards
$defaults = @{
  's04.txt' = 'Tỉnh An Giang'; 's05.txt' = 'Tỉnh Cà Mau'; 's06.txt' = 'Tỉnh Đồng Nai'; 's07.txt' = 'Tỉnh Đồng Tháp';
  's08.txt' = 'Tỉnh Tây Ninh'; 's09.txt' = 'Tỉnh Vĩnh Long'; 's21.txt' = 'Tỉnh Quảng Trị'
}
$provRe = '^(Tỉnh |TP\. |QUẢNG BÌNH$)'
$wardRe = '^(P\. |X\. |Phường |Xã |Đặc khu )'
$wards = @{}
$files = @('s04.txt','s05.txt','s06.txt','s07.txt','s08.txt','s09.txt','s10.txt','s11.txt','s12.txt','s13.txt','s14.txt','s15.txt','s16.txt','s17.txt','s18.txt','s19.txt','s20.txt','s21.txt','s23.txt','s24.txt','s25.txt','s26.txt','s27.txt','s28.txt')
foreach ($f in $files) {
  $lines = Get-Content -Encoding UTF8 (Join-Path $dump $f)
  foreach ($ln in $lines) {
    $c = Parse-Line $ln
    $provs = @()
    foreach ($k in $c.Keys) {
      $v = Clean $c[$k]
      if ($v -match $provRe) { $provs += (Pretty-Prov $v) }
      elseif ($v -match $wardRe -and $provs.Count -gt 0) {
        $old = $provs[0]
        $new = if ($provs.Count -ge 2) { $provs[1] } elseif ($defaults.ContainsKey($f)) { $defaults[$f] } else { $old }
        $w = $v -replace '^Phường ', 'P. ' -replace '^Xã ', 'X. '
        $key = "$w|$old|$new"
        if (-not $wards.ContainsKey($key)) { $wards[$key] = [ordered]@{ w = $w; o = $old; p = $new } }
        $provs = @()
      }
    }
  }
}
$wardList = $wards.Values | Sort-Object { $_.p }, { $_.w }
$obj = [ordered]@{ agencies = $agencies; codes = $codes; wards = @($wardList) }
$json = $obj | ConvertTo-Json -Depth 5 -Compress
[System.IO.File]::WriteAllText($outFile, "window.DATA=$json;", (New-Object System.Text.UTF8Encoding($false)))
"agencies=$($agencies.Count) codes=$($codes.Count) wards=$($wards.Count)"
$wardList | Group-Object p | ForEach-Object { "$($_.Name): $($_.Count) [" + (($_.Group | Group-Object o | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join ', ') + "]" }
