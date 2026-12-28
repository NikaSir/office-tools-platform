$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
if($env:RUNNER_ENVIRONMENT -eq 'github-hosted'){
    $docs=[Environment]::GetFolderPath('MyDocuments')
    if(!$docs -or (Test-Path (Join-Path $docs 'Office Tools'))){throw 'Expected fresh hosted profile before UI tests'}
    Set-Content -LiteralPath "$env:RUNNER_TEMP/office-clean-profile.txt" -Value $docs
}
$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$vs = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -property installationPath
if (!$vs) { throw 'Visual Studio Build Tools not found.' }
$csc = Join-Path $vs 'MSBuild\Current\Bin\Roslyn\csc.exe'
$refs = "${env:ProgramFiles(x86)}\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8"
if (!(Test-Path $csc) -or !(Test-Path "$refs\mscorlib.dll")) { throw 'C# compiler and .NET Framework 4.8 reference assemblies required.' }
$references = @('mscorlib','System','System.Core','System.Windows.Forms','System.Drawing','System.Runtime.Serialization','System.Xml','System.IO.Compression','System.IO.Compression.FileSystem','Microsoft.CSharp') | ForEach-Object { "/reference:$refs\$_.dll" }
$resources = Get-ChildItem src/icons/*.ico | ForEach-Object { "/resource:$($_.FullName),OfficeTools.Icons.$($_.Name)" }
New-Item -ItemType Directory -Force build,dist | Out-Null
& $csc /nologo /nostdlib+ /noconfig /langversion:7.3 /codepage:65001 /target:winexe /platform:x64 /optimize+ /utf8output /deterministic+ /win32manifest:src/app.manifest /win32icon:src/icons/launcher.ico /out:dist/OfficeLauncher.exe @references @resources src/Catalog.cs src/ManagedCommands.cs src/Runtime.cs src/OutlookLifecycle.cs src/OutlookManagement.cs src/Portable.cs src/Program.cs src/Brand.cs src/NikaSPalette.cs src/NikaSSettingsControls.cs src/NikaSSettingsTabs.cs src/NikaSWindow.cs src/DialogPlacement.cs src/LauncherCards.cs src/LauncherDialogs.cs src/SettingsBackup.cs src/SettingsBackupUi.cs src/OfficeExtensions.cs src/ConversationExtension.cs src/ExplorerExtension.cs src/ExtensionsDialog.cs src/AppDiscovery.cs src/OfficeDiscovery.cs src/ProfilePresets.cs src/AssemblyInfo.cs
if ($LASTEXITCODE -ne 0) { throw 'Compilation failed.' }
& $csc /nologo /nostdlib+ /noconfig /langversion:7.3 /codepage:65001 /target:exe /platform:x64 /out:build/CatalogChecks.exe @references src/Catalog.cs src/ManagedCommands.cs src/Runtime.cs src/OutlookLifecycle.cs src/OutlookManagement.cs src/AppDiscovery.cs src/OfficeDiscovery.cs src/ProfilePresets.cs src/OfficeExtensions.cs src/ConversationExtension.cs src/ExplorerExtension.cs tests/CatalogChecks.cs
if ($LASTEXITCODE -ne 0) { throw 'Test compilation failed.' }
& build/CatalogChecks.exe
if ($LASTEXITCODE -ne 0) { throw 'Catalog tests failed.' }
& $csc /nologo /nostdlib+ /noconfig /langversion:7.3 /codepage:65001 /target:exe /platform:x64 /out:build/SettingsBackupChecks.exe @references src/Catalog.cs src/ManagedCommands.cs src/Runtime.cs src/OutlookLifecycle.cs src/OutlookManagement.cs src/AppDiscovery.cs src/OfficeDiscovery.cs src/ProfilePresets.cs src/OfficeExtensions.cs src/ConversationExtension.cs src/ExplorerExtension.cs src/SettingsBackup.cs tests/SettingsBackupChecks.cs
if ($LASTEXITCODE -ne 0) { throw "Settings backup test compilation failed." }
& build/SettingsBackupChecks.exe
if ($LASTEXITCODE -ne 0) { throw "Settings backup checks failed." }
& $csc /nologo /nostdlib+ /noconfig /langversion:7.3 /codepage:65001 /target:exe /platform:x64 /out:build/BrandChecks.exe @references @resources src/Catalog.cs src/ManagedCommands.cs src/Runtime.cs src/OutlookLifecycle.cs src/OutlookManagement.cs src/Brand.cs src/NikaSPalette.cs src/NikaSSettingsControls.cs src/NikaSSettingsTabs.cs tests/BrandChecks.cs
if ($LASTEXITCODE -ne 0) { throw 'Brand checks compilation failed.' }
& build/BrandChecks.exe (Resolve-Path dist/OfficeLauncher.exe).Path
if ($LASTEXITCODE -ne 0) { throw 'Brand checks failed.' }
& $csc /nologo /nostdlib+ /noconfig /langversion:7.3 /codepage:65001 /target:exe /platform:x64 /main:OfficeTools.LauncherUiChecks /out:build/LauncherUiChecks.exe @references @resources src/Catalog.cs src/ManagedCommands.cs src/Runtime.cs src/OutlookLifecycle.cs src/OutlookManagement.cs src/Portable.cs src/Program.cs src/Brand.cs src/NikaSPalette.cs src/NikaSSettingsControls.cs src/NikaSSettingsTabs.cs src/NikaSWindow.cs src/DialogPlacement.cs src/LauncherCards.cs src/LauncherDialogs.cs src/SettingsBackup.cs src/SettingsBackupUi.cs src/OfficeExtensions.cs src/ConversationExtension.cs src/ExplorerExtension.cs src/ExtensionsDialog.cs src/AppDiscovery.cs src/OfficeDiscovery.cs src/ProfilePresets.cs tests/LauncherUiChecks.cs
if ($LASTEXITCODE -ne 0) { throw 'Launcher UI test compilation failed.' }
Copy-Item src/OfficeLauncher.exe.config build/LauncherUiChecks.exe.config
& build/LauncherUiChecks.exe (Join-Path $PWD 'build/Launcher-0.1.3-ui.png')
if ($LASTEXITCODE -ne 0) { throw 'Launcher UI checks failed.' }
$versionInfo=(Get-Item dist/OfficeLauncher.exe).VersionInfo
if($versionInfo.ProductVersion -ne '0.1.3' -or $versionInfo.FileVersion -ne '0.1.3.1'){throw 'Release version metadata mismatch.'}
Copy-Item src/OfficeLauncher.exe.config,LICENSE,README.md,RELEASE_NOTES.md dist/
$zip='build/OfficeLauncher_0.1.3_win-x64_portable.zip'
Compress-Archive -Path 'dist/*' -DestinationPath $zip -Force
$expanded='build/verified'
if(Test-Path $expanded){Remove-Item $expanded -Recurse -Force}
Expand-Archive $zip $expanded
foreach($file in 'OfficeLauncher.exe','OfficeLauncher.exe.config','LICENSE','README.md','RELEASE_NOTES.md'){
 if((Get-FileHash "dist/$file").Hash -ne (Get-FileHash "$expanded/$file").Hash){throw "Mismatch: $file"}
}
if((Get-Item $zip).Length -gt 2000000){throw 'ZIP exceeds target budget.'}
Get-FileHash $zip -Algorithm SHA256 | Format-List


