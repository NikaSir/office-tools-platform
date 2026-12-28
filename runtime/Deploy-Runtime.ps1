[CmdletBinding()]
param(
    [string]$Root,
    [string]$Archive,
    [string]$CoreArchive,
    [switch]$Download
)
$ErrorActionPreference='Stop'
Set-StrictMode -Version Latest
if(!$Root){
    $docs=[Environment]::GetFolderPath([Environment+SpecialFolder]::MyDocuments)
    if([string]::IsNullOrWhiteSpace($docs) -or !(Test-Path -LiteralPath $docs -PathType Container)){throw 'Documents unavailable.'}
    $Root=Join-Path $docs 'Office Tools'
}
$Root=[IO.Path]::GetFullPath($Root)
$manifest=Get-Content -LiteralPath (Join-Path $PSScriptRoot 'runtime-package.json') -Raw | ConvertFrom-Json
if($manifest.schemaVersion -ne 1 -or $manifest.architecture -ne 'x64' -or $manifest.runtimeVersion -ne '10.0.16' -or $manifest.file -ne 'windowsdesktop-runtime-10.0.16-win-x64.zip' -or $manifest.url -ne 'https://builds.dotnet.microsoft.com/dotnet/WindowsDesktop/10.0.16/windowsdesktop-runtime-10.0.16-win-x64.zip' -or $manifest.sha512 -ne '081637c3a6da892d79d44b7590bbfb5d773788999b91b56dc3a944bc292f5c52a158861b3d71f685037702604aec89e48b2d938407d44b582eb80513de361a76'){throw 'Unrecognized runtime manifest.'}
if($manifest.coreFile -ne 'dotnet-runtime-10.0.16-win-x64.zip' -or $manifest.coreUrl -ne 'https://builds.dotnet.microsoft.com/dotnet/Runtime/10.0.16/dotnet-runtime-10.0.16-win-x64.zip' -or $manifest.coreSha512 -ne '49d59abed15d08c1369a9b8b4441dc472ef95a915d38c0c1090d0b2d6b5fa9e430cf4e6a410629afeab54dac4b3b0d102ebcdc07ae3930f5954dcf8fe0c30858'){throw 'Unrecognized Core runtime manifest.'}
function Get-VerifiedArchive([string]$path,[string]$file,[string]$url,[string]$hash){
    if(!$path){$path=Join-Path $PSScriptRoot $file}
    $path=[IO.Path]::GetFullPath($path)
    if(!(Test-Path -LiteralPath $path -PathType Leaf)){
        if(!$Download){throw "Missing Microsoft archive: $path. Supply both archives or explicitly use -Download."}
        $tmp="$path.$([Guid]::NewGuid().ToString('N')).download"
        try{
            Invoke-WebRequest -UseBasicParsing -Uri $url -OutFile $tmp
            if((Get-FileHash -LiteralPath $tmp -Algorithm SHA512).Hash -ne $hash){throw 'Downloaded file SHA512 mismatch.'}
            [IO.File]::Move($tmp,$path)
        }finally{if(Test-Path -LiteralPath $tmp){Remove-Item -LiteralPath $tmp -Force}}
    }
    if((Get-FileHash -LiteralPath $path -Algorithm SHA512).Hash -ne $hash){throw 'Runtime archive SHA512 mismatch; no files extracted.'}
    return $path
}
$Archive=Get-VerifiedArchive $Archive $manifest.file $manifest.url $manifest.sha512
$CoreArchive=Get-VerifiedArchive $CoreArchive $manifest.coreFile $manifest.coreUrl $manifest.coreSha512
$parent=Join-Path $Root 'Runtime/dotnet'
New-Item -ItemType Directory -Path $parent -Force | Out-Null
$destination=Join-Path $parent ($manifest.runtimeVersion+'-x64')
$version=$manifest.runtimeVersion
function Assert-Runtime([string]$path){
    foreach($part in @('dotnet.exe',"host/fxr/$version/hostfxr.dll","shared/Microsoft.NETCore.App/$version/coreclr.dll","shared/Microsoft.WindowsDesktop.App/$version/System.Windows.Forms.dll")){
        if(!(Test-Path -LiteralPath (Join-Path $path $part) -PathType Leaf)){throw "Runtime incomplete: $part"}
    }
    $list=@(& (Join-Path $path 'dotnet.exe') --list-runtimes)
    if($LASTEXITCODE -ne 0 -or !($list -match "^Microsoft.NETCore.App $version " ) -or !($list -match "^Microsoft.WindowsDesktop.App $version ")){throw 'Runtime enumeration failed.'}
}
# Verify every file against the original ZIP when reusing an existing deployment.
# No binary from an existing destination runs before archive comparison.
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zips=@()
$stage=Join-Path $parent ('.stage-'+[Guid]::NewGuid().ToString('N'))
$paths=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$entries=@()
try{
    $zips+=@([IO.Compression.ZipFile]::OpenRead($CoreArchive))
    $zips+=@([IO.Compression.ZipFile]::OpenRead($Archive))
    $total=0L
    foreach($zip in $zips){
    if($zip.Entries.Count -gt 10000){throw 'Too many ZIP entries.'}
    foreach($entry in $zip.Entries){
        $n=$entry.FullName.Replace('\','/')
        if($n.StartsWith('/') -or $n.Contains(':') -or ($n.Split('/') -contains '..') -or ($n.Split('/') -contains '.')){throw "Unsafe ZIP path: $n"}
        if(($entry.ExternalAttributes -band 0x400) -ne 0 -or (($entry.ExternalAttributes -shr 16) -band 0xF000) -eq 0xA000){throw "Unsafe ZIP link: $n"}
        if($n.EndsWith('/')){continue}
        if(!$paths.Add($n)){
            if($zip -eq $zips[1] -and $n -match '^(LICENSE|THIRD[-_ ]?PARTY[-_ ]?NOTICES|ThirdPartyNotices)(\.txt)?$'){
                $n="Notices/Desktop/$n"
                if(!$paths.Add($n)){throw "Duplicate notice path: $n"}
            }else{throw "Duplicate ZIP path: $n"}
        }
        $total+=$entry.Length
        if($total -gt 1GB){throw 'ZIP extraction limit exceeded.'}
        $entries+=@([pscustomobject]@{Entry=$entry;Name=$n})
    }
    }
    if(Test-Path -LiteralPath $destination){
        if((Get-Item -LiteralPath $destination).Attributes -band [IO.FileAttributes]::ReparsePoint){throw 'Runtime directory is a reparse point.'}
        # Never traverse junctions in an existing tree.
        $queue=[Collections.Generic.Queue[string]]::new();$queue.Enqueue($destination);$actual=0
        while($queue.Count){
            foreach($item in Get-ChildItem -LiteralPath ($queue.Dequeue()) -Force){
                if($item.Attributes -band [IO.FileAttributes]::ReparsePoint){throw 'Unexpected link in existing runtime.'}
                if($item.PSIsContainer){$queue.Enqueue($item.FullName)}else{$actual++}
            }
        }
        if($actual -ne $entries.Count){throw 'Existing runtime differs from archive, refusing overwrite.'}
        foreach($file in $entries){
            $target=Join-Path $destination $file.Name
            if(!(Test-Path -LiteralPath $target -PathType Leaf)){throw "Existing runtime missing $($file.Name)"}
            $sha=[Security.Cryptography.SHA256]::Create()
            $stream=$file.Entry.Open()
            try{$expected=[BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-','')}finally{$stream.Dispose();$sha.Dispose()}
            if((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $expected){throw "Existing runtime modified: $($file.Name). Refusing overwrite."}
        }
        Assert-Runtime $destination
        Write-Output $destination
        return
    }
    New-Item -ItemType Directory -Path $stage | Out-Null
    $prefix=[IO.Path]::GetFullPath($stage)+[IO.Path]::DirectorySeparatorChar
    foreach($file in $entries){
        $target=[IO.Path]::GetFullPath((Join-Path $stage $file.Name))
        if(!$target.StartsWith($prefix,[StringComparison]::OrdinalIgnoreCase)){throw 'ZIP traversal.'}
        New-Item -ItemType Directory -Path ([IO.Path]::GetDirectoryName($target)) -Force | Out-Null
        $stream=$file.Entry.Open()
        try{
            $output=[IO.File]::Open($target,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
            try{$stream.CopyTo($output)}finally{$output.Dispose()}
        }finally{$stream.Dispose()}
    }
    Assert-Runtime $stage
    [IO.Directory]::Move($stage,$destination)
    Write-Output $destination
}finally{
    foreach($zip in $zips){$zip.Dispose()}
    if(Test-Path -LiteralPath $stage){Remove-Item -LiteralPath $stage -Recurse -Force}
}
