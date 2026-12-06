# בונה ומרכיב את תיקיית ההתקנה dist\app
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
Set-Location $root

dotnet build src/BookletAddin/BookletAddin.csproj -c Release
if ($LASTEXITCODE -ne 0) { throw "build failed" }

$out = Get-ChildItem -Path "src/BookletAddin/bin" -Recurse -Filter BookletAddin.dll |
       Where-Object { $_.FullName -match 'Release' } | Select-Object -First 1
if (-not $out) { throw "BookletAddin.dll not found" }

$app = Join-Path $root 'dist/app'
if (Test-Path $app) { Remove-Item $app -Recurse -Force }
New-Item -ItemType Directory -Path "$app/x64","$app/x86" -Force | Out-Null

Copy-Item "$($out.DirectoryName)/BookletAddin.dll" $app
Copy-Item "$($out.DirectoryName)/PdfiumViewer.dll" $app

# ה-DLL הנייטיבי של PDFium, בשתי הגרסאות (Word יכול להיות 32 או 64 ביט)
foreach ($pair in @(@('pdfiumviewer.native.x86_64.v8-xfa','x64'), @('pdfiumviewer.native.x86.v8-xfa','x86'))) {
    $f = Get-ChildItem "$env:USERPROFILE/.nuget/packages/$($pair[0])" -Recurse -Filter pdfium.dll | Select-Object -First 1
    if (-not $f) { throw "pdfium.dll not found for $($pair[1])" }
    Copy-Item $f.FullName "$app/$($pair[1])/pdfium.dll"
}

Get-ChildItem $app -Recurse | ForEach-Object { Write-Host $_.FullName }
