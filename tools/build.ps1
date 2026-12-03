# Build lại index.html từ file Excel.
# Cách chạy (PowerShell, trong thư mục tools):
#   .\build.ps1 -Excel "C:\đường\dẫn\file.xlsx"
param([Parameter(Mandatory = $true)][string]$Excel)
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
$work = Join-Path $env:TEMP ('duongthu-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $work | Out-Null
Copy-Item $Excel "$work\data.zip"
Expand-Archive "$work\data.zip" "$work\x" -Force
& "$here\dump.ps1" -x "$work\x" -out "$work\dump" | Out-Null
# Sheet 901 có rất nhiều ô rác ở cột xa: chỉ giữ cột A-Z
$l = Get-Content -Encoding UTF8 "$work\dump\s01.txt"
($l | ForEach-Object { ($_ -split ' \| ' | Where-Object { $_ -match '^[A-Z]\d+=' -or $_ -match '^###' }) -join ' | ' }) | Out-File -Encoding utf8 "$work\dump\s01b.txt"
& "$here\extract.ps1" -dump "$work\dump" -outFile "$work\data.js"
& "$here\compact.ps1" -in "$work\data.js" -out "$work\data.json"
$src = [IO.File]::ReadAllText("$here\src.html", [Text.Encoding]::UTF8)
$d = [IO.File]::ReadAllText("$work\data.json", [Text.Encoding]::UTF8).Replace('</', '<\/')
[IO.File]::WriteAllText((Join-Path (Split-Path $here) 'index.html'), $src.Replace('/*DATA*/', $d), (New-Object Text.UTF8Encoding($false)))
Remove-Item -Recurse -Force $work
"Xong: đã ghi index.html"
