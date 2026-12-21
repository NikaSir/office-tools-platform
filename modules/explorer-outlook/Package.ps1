# SPDX-License-Identifier: MIT
# Create a candidate MSIX; no certificate generation, trust changes, install or signing.
param(
    [Parameter(Mandatory=$true)][string]$Publisher,
    [string]$OutputPath = (Join-Path $PSScriptRoot 'OfficeSendToOutlook_0.1.0-beta001_win-x64_unsigned.msix')
)
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($Publisher) -or $Publisher -eq 'CN=UNCONFIGURED') {
    throw 'Specify the approved signing certificate subject, or an explicit CI-only placeholder.'
}
$bin = Join-Path $PSScriptRoot 'build'
$license = Join-Path $PSScriptRoot 'LICENSE'
if (!(Test-Path -LiteralPath $license -PathType Leaf)) {
    $license = Join-Path $PSScriptRoot '..\..\LICENSE'
}
$makeappx = Get-Command makeappx.exe -ErrorAction SilentlyContinue
if ($makeappx) {
    $tool = $makeappx.Source
} else {
    $sdk = Join-Path ${env:ProgramFiles(x86)} 'Windows Kits\10\bin'
    $candidate = Get-ChildItem -LiteralPath $sdk -Directory | Where-Object {
        $_.Name -match '^\d+\.\d+\.\d+\.\d+$' -and
        (Test-Path -LiteralPath (Join-Path $_.FullName 'x64\makeappx.exe') -PathType Leaf)
    } | Sort-Object { [version]$_.Name } -Descending | Select-Object -First 1
    if (!$candidate) { throw 'Windows SDK MakeAppx.exe not found.' }
    $tool = Join-Path $candidate.FullName 'x64\makeappx.exe'
}
$output = [System.IO.Path]::GetFullPath($OutputPath)
if (Test-Path -LiteralPath $output) { throw 'Refusing to overwrite an existing package.' }
$stage = Join-Path ([System.IO.Path]::GetTempPath()) ('OfficeToolsPack-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $stage | Out-Null
try {
    foreach ($name in @('OfficeExplorerOutlook.dll','OfficeSendToOutlook.exe')) {
        Copy-Item -LiteralPath (Join-Path $bin $name) -Destination $stage
    }
    Copy-Item -LiteralPath $license -Destination (Join-Path $stage 'LICENSE')
    [xml]$manifest = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'AppxManifest.template.xml') -Raw
    $manifest.Package.Identity.Publisher = $Publisher
    $manifest.Save((Join-Path $stage 'AppxManifest.xml'))
    $assets = New-Item -ItemType Directory -Path (Join-Path $stage 'Assets')
    Add-Type -AssemblyName System.Drawing
    foreach ($item in @(@{Name='StoreLogo.png';Size=50}, @{Name='Square150x150Logo.png';Size=150}, @{Name='Square44x44Logo.png';Size=44})) {
        $size = [int]$item.Size
        $bmp = [System.Drawing.Bitmap]::new($size,$size)
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        try {
            $g.Clear([System.Drawing.Color]::FromArgb(26,77,132))
            $pad = [int]($size * .20)
            $height = [int]($size * .38)
            $top = [int](($size-$height)/2)
            $g.FillRectangle([System.Drawing.Brushes]::White,$pad,$top,($size-2*$pad),$height)
            $pen = [System.Drawing.Pen]::new([System.Drawing.Color]::FromArgb(26,77,132),[single]([Math]::Max(1,$size/25)))
            try {
                $g.DrawLine($pen,$pad,$top,([int]($size/2)),($top+[int]($height*.55)))
                $g.DrawLine($pen,($size-$pad),$top,([int]($size/2)),($top+[int]($height*.55)))
            } finally { $pen.Dispose() }
            $bmp.Save((Join-Path $assets.FullName $item.Name),[System.Drawing.Imaging.ImageFormat]::Png)
        } finally { $g.Dispose(); $bmp.Dispose() }
    }
    & $tool pack /d $stage /p $output
    if ($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath $output)) { throw 'MakeAppx pack failed.' }
    $verify = Join-Path $stage 'verify'
    & $tool unpack /p $output /d $verify
    if ($LASTEXITCODE -ne 0) { throw 'MakeAppx unpack verification failed.' }
    foreach ($name in @('OfficeExplorerOutlook.dll','OfficeSendToOutlook.exe','LICENSE')) {
        if ((Get-FileHash -LiteralPath (Join-Path $stage $name)).Hash -ne (Get-FileHash -LiteralPath (Join-Path $verify $name)).Hash) { throw "Payload mismatch: $name" }
    }
    [xml]$check = Get-Content -LiteralPath (Join-Path $verify 'AppxManifest.xml') -Raw
    if ($check.Package.Identity.Publisher -ne $Publisher) { throw 'Publisher mismatch.' }
    Write-Output "Validated unsigned package: $output"
} finally {
    Remove-Item -LiteralPath $stage -Recurse -Force
}
