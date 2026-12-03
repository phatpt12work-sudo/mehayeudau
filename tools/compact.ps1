param([string]$in, [string]$out)
$t = [IO.File]::ReadAllText($in, [Text.Encoding]::UTF8)
$j = $t.Substring(12).TrimEnd(';') | ConvertFrom-Json
$provs = New-Object System.Collections.Generic.List[string]
function PIdx([string]$p) { $i = $provs.IndexOf($p); if ($i -lt 0) { $provs.Add($p); $i = $provs.Count - 1 }; return $i }
$wards = @(); foreach ($w in $j.wards) { $wards += ,@($w.w, (PIdx $w.o), (PIdx $w.p)) }
$ag = @(); foreach ($a in $j.agencies) { $ag += ,@($a.n, $a.a, $a.r, $a.g) }
$cd = @(); foreach ($c in $j.codes) { $cd += ,@($c.c, $c.r, $c.n) }
$obj = [ordered]@{ provs = $provs.ToArray(); wards = $wards; agencies = $ag; codes = $cd }
$json = $obj | ConvertTo-Json -Depth 4 -Compress
[IO.File]::WriteAllText($out, $json, (New-Object Text.UTF8Encoding($false)))
"bytes=$((Get-Item $out).Length) provs=$($provs.Count)"
