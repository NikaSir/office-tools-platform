$ErrorActionPreference='Stop'
Set-StrictMode -Version Latest
Set-Location (Split-Path $PSScriptRoot -Parent)
$manifest=Get-Content runtime/runtime-package.json -Raw | ConvertFrom-Json
New-Item -ItemType Directory -Force build/runtime-kit | Out-Null
$payload=Join-Path (Resolve-Path build/runtime-kit) $manifest.file
$corePayload=Join-Path (Resolve-Path build/runtime-kit) $manifest.coreFile
$trial=Join-Path $env:RUNNER_TEMP ('office-tools-runtime-'+[Guid]::NewGuid().ToString('N'))
try {
    $root=& ./runtime/Deploy-Runtime.ps1 -Root $trial -Archive $payload -CoreArchive $corePayload -Download
    $again=& ./runtime/Deploy-Runtime.ps1 -Root $trial -Archive $payload -CoreArchive $corePayload
    if($root -ne $again){throw 'Runtime redeployment changed destination.'}
    # Corrupted archive must fail without modifying deployed runtime.
    $bad=Join-Path $env:RUNNER_TEMP ('bad-'+[Guid]::NewGuid().ToString('N')+'.zip')
    Set-Content -LiteralPath $bad -Value 'invalid'
    try {
        $rejected=$false
        try { & ./runtime/Deploy-Runtime.ps1 -Root $trial -Archive $bad -CoreArchive $corePayload } catch { if($_.Exception.Message -notmatch 'SHA512 mismatch'){throw};$rejected=$true }
        if(!$rejected){throw 'Corrupt Desktop archive accepted.'}
        $rejected=$false
        try { & ./runtime/Deploy-Runtime.ps1 -Root $trial -Archive $payload -CoreArchive $bad } catch { if($_.Exception.Message -notmatch 'SHA512 mismatch'){throw};$rejected=$true }
        if(!$rejected){throw 'Corrupt Core archive accepted.'}
    } finally {Remove-Item -LiteralPath $bad -Force}
    dotnet publish tests/RuntimeProbe/RuntimeProbe.csproj -c Release -r win-x64 --self-contained false --output build/probe
    if($LASTEXITCODE -ne 0){throw 'Runtime probe compilation failed.'}
    # Use the same selection and process-local environment handling as Launcher.
    & build/CatalogChecks.exe $trial (Resolve-Path build/probe/RuntimeProbe.exe).Path
    if($LASTEXITCODE -ne 0){throw 'Runtime probe failed.'}
    Copy-Item runtime/Deploy-Runtime.ps1,runtime/runtime-package.json,runtime/README.md,LICENSE build/runtime-kit/
    $zip='build/OfficeToolsRuntime_0.1.0-beta001_win-x64_portable.zip'
    Compress-Archive -Path 'build/runtime-kit/*' -DestinationPath $zip -CompressionLevel NoCompression -Force
    Get-FileHash -LiteralPath $zip -Algorithm SHA256 | Format-List
} finally {
    if(Test-Path -LiteralPath $trial){Remove-Item -LiteralPath $trial -Recurse -Force}
}
