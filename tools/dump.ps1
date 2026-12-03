param([string]$x, [string]$out)
New-Item -ItemType Directory -Force $out | Out-Null
[xml]$ss = Get-Content -Raw -Encoding UTF8 "$x\xl\sharedStrings.xml"
$strings = @()
foreach ($si in $ss.sst.si) {
  if ($si.t -ne $null) { if ($si.t -is [string]) { $strings += $si.t } else { $strings += $si.t.'#text' } }
  else { $s = ''; foreach ($r in $si.r) { if ($r.t -is [string]) { $s += $r.t } else { $s += $r.t.'#text' } }; $strings += $s }
}
[xml]$wb = Get-Content -Raw -Encoding UTF8 "$x\xl\workbook.xml"
[xml]$rels = Get-Content -Raw -Encoding UTF8 "$x\xl\_rels\workbook.xml.rels"
$map = @{}; foreach ($r in $rels.Relationships.Relationship) { $map[$r.Id] = $r.Target }
$i = 0
foreach ($sh in $wb.workbook.sheets.sheet) {
  $i++
  $rid = $sh.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
  $target = $map[$rid] -replace '^/xl/', ''
  [xml]$s = Get-Content -Raw -Encoding UTF8 "$x\xl\$target"
  $lines = New-Object System.Collections.Generic.List[string]
  $merges = @()
  if ($s.worksheet.mergeCells) { foreach ($m in $s.worksheet.mergeCells.mergeCell) { $merges += $m.ref } }
  foreach ($row in $s.worksheet.sheetData.row) {
    $cells = @()
    foreach ($c in $row.c) {
      $v = $null
      if ($c.t -eq 's') { $v = $strings[[int]$c.v] }
      elseif ($c.t -eq 'inlineStr') { $v = $c.is.t }
      else { $v = $c.v }
      $f = ''; if ($c.f) { $f = ' {=' + ($(if ($c.f -is [string]) { $c.f } else { $c.f.'#text' })) + '}' }
      if ($v -ne $null -and "$v" -ne '' -or $f) { $cells += "$($c.r)=$v$f" }
    }
    if ($cells.Count) { $lines.Add(($cells -join ' | ')) }
  }
  $name = $sh.name
  $hdr = "### SHEET $i : $name  (state=$($sh.state)) file=$target merges=$($merges -join ',')"
  ($hdr + "`n" + ($lines -join "`n")) | Out-File -Encoding utf8 "$out\s$('{0:D2}' -f $i).txt"
  "$i`t$name`t$target`t$($lines.Count) rows"
}
