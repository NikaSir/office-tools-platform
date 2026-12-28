param(
    [Parameter(Mandatory=$true)][string]$Inputs,
    [Parameter(Mandatory=$true)][string]$LauncherZip
)
$ErrorActionPreference='Stop'
$ProgressPreference='SilentlyContinue'
Set-StrictMode -Version Latest
$repo=(Resolve-Path "$PSScriptRoot/..").Path
$inputs=(Resolve-Path $Inputs).Path
$launcherZip=(Resolve-Path $LauncherZip).Path
$lock=Get-Content "$repo/ci/bundle-inputs.json" -Raw | ConvertFrom-Json
$work=Join-Path $env:RUNNER_TEMP ("OfficeToolsBundle-"+[Guid]::NewGuid().ToString("N"))
$stage=Join-Path $work 'stage'
New-Item $stage -ItemType Directory -Force | Out-Null
function Hash([string]$path) { (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant() }
function Demand([bool]$condition,[string]$message) { if(!$condition){throw $message} }
function Unpack([string]$zip,[string]$directory) {
    New-Item $directory -ItemType Directory -Force | Out-Null
    Expand-Archive -LiteralPath $zip -DestinationPath $directory -ErrorAction Stop
}
function Copy-Contents([string]$source,[string]$dest) {
    New-Item $dest -ItemType Directory -Force | Out-Null
    Get-ChildItem -LiteralPath $source -Force | ForEach-Object {
        $target=Join-Path $dest $_.Name
        if(Test-Path -LiteralPath $target){throw "Duplicate bundle entry: $target"}
        Copy-Item -LiteralPath $_.FullName -Destination $target -Recurse -Force
    }
}
function Call-Static($type,[string]$name,[object[]]$arguments) {
    $method=$type.GetMethod($name,[Reflection.BindingFlags]'Static,NonPublic,Public')
    Demand ($null -ne $method) "Required verifier missing: $name"
    # All release verifiers take exactly one string. Explicitly unbox PSObject
    # wrappers before invoking Framework reflection from Windows PowerShell.
    Demand ($arguments.Count -eq 1) "Unexpected verifier parameter count: $name"
    $raw=New-Object 'System.Object[]' 1
    $raw[0]=[string]$arguments[0].PSObject.BaseObject
    try { return $method.Invoke($null,$raw) }
    catch { throw $_.Exception.GetBaseException() }
}
function Read-Module([string]$setup,[string]$hostName) {
    $assembly=[Reflection.Assembly]::Load([IO.File]::ReadAllBytes($setup))
    $resource=$assembly.GetManifestResourceStream("OfficeTools.Addin.$hostName.dll")
    Demand ($null -ne $resource) "Missing embedded $hostName module"
    $memory=New-Object IO.MemoryStream
    try { $resource.CopyTo($memory); return [Reflection.Assembly]::Load($memory.ToArray()).GetType('OfficeTools.Unified.ModuleCommands',$true) }
    finally { $resource.Dispose();$memory.Dispose() }
}
function Verify-TreePreference($outlook,[string]$ticker,[string]$scratch) {
    $settings=$outlook.Assembly.GetType('OfficeTools.Unified.AddinSettings',$true)
    $worker=[Reflection.Assembly]::Load([IO.File]::ReadAllBytes((Join-Path $ticker 'OfficeMailTicker.exe'))).GetType('OutlookMailTicker.ExperimentalConversation',$true)
    $flags=[Reflection.BindingFlags]'Static,NonPublic,Public'
    $read=$settings.GetMethod('ReadFromDirectory',$flags)
    $ribbon=$outlook.Assembly.GetType('OfficeTools.Unified.FileLinks',$true).GetMethod('Ribbon',$flags,$null,[type[]]@([string],$settings),$null)
    $check=$worker.GetMethod('StandardPreference',$flags)
    $registered=$worker.GetMethod('RegisteredOptIn',$flags)
    $allowed=$outlook.GetMethod('TreeEnabled',$flags,$null,[type[]]@([Microsoft.Win32.RegistryKey],[bool]),$null)
    $tree=$settings.GetField('Tree',[Reflection.BindingFlags]'Instance,NonPublic,Public')
    Demand ($null -ne $read -and $null -ne $check -and $null -ne $registered -and $null -ne $tree -and $null -ne $ribbon -and $null -ne $allowed) 'Preference or registration methods missing'
    New-Item $scratch -ItemType Directory -Force | Out-Null
    $on="version=1`noutlook1c=1`noutlookFiles=1`nword1c=1`nwordFiles=1`ntree=1`nagenda=1`ntheme=system`n"
    $keyPath='Software\OfficeTools\BundlePreferenceTest-'+[Guid]::NewGuid().ToString('N')
    $root=[Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($keyPath)
    try{
        $reg=$root.CreateSubKey('Software\Microsoft\Office\Outlook\Addins\OfficeTools.Addin.Outlook')
        try{
            $reg.SetValue('OfficeToolsAddinOwner','{6C1AE129-55C6-46DA-95D2-41DC4AED5360}')
            $reg.SetValue('LoadBehavior',3)
            $reg.SetValue('TreePreferenceSchema',2)
            $reg.SetValue('PackageVersion',[string]$lock.components[2].version)
            $registryArgs=New-Object 'System.Object[]' 2
            $registryArgs[0]=$root.PSObject.BaseObject
            $registryArgs[1]=[string]$scratch.PSObject.BaseObject
            foreach($case in @(
                @{Legacy=$null;Current=$null;Flag=1;Expected=$true},
                @{Legacy=$null;Current=$null;Flag=0;Expected=$true},
                @{Legacy=$on.Replace('tree=1','tree=0');Current=$null;Flag=0;Expected=$true},
                @{Legacy=$on;Current=$on;Flag=0;Expected=$true},
                @{Legacy=$on;Current=$on.Replace('tree=1','tree=0');Flag=1;Expected=$false}
            )){
                foreach($file in @('settings.v1.txt','settings.v2.txt')){ $path=Join-Path $scratch $file;if(Test-Path $path){Remove-Item -LiteralPath $path} }
                if($null -ne $case.Legacy){[IO.File]::WriteAllText((Join-Path $scratch 'settings.v1.txt'),[string]$case.Legacy)}
                if($null -ne $case.Current){[IO.File]::WriteAllText((Join-Path $scratch 'settings.v2.txt'),[string]$case.Current)}
                $reg.SetValue('TreeExperimentEnabled',[int]$case.Flag)
                $args1=New-Object 'System.Object[]' 1
                $args1[0]=[string]$scratch.PSObject.BaseObject
                $initial=$read.Invoke($null,$args1)
                $addinValue=[bool]$tree.GetValue($initial.PSObject.BaseObject)
                $workerValue=[bool]$check.Invoke($null,$args1)
                $launchAllowed=[bool]$registered.Invoke($null,$registryArgs)
                $addinArgs=New-Object 'System.Object[]' 2
                $addinArgs[0]=$root.PSObject.BaseObject;$addinArgs[1]=$addinValue
                $addinAllowed=[bool]$allowed.Invoke($null,$addinArgs)
                Demand ($addinValue -eq $case.Expected -and $workerValue -eq $case.Expected -and $launchAllowed -eq $case.Expected -and $addinAllowed -eq $case.Expected) 'Add-in/Ticker standard preference or actual registration authorization mismatch'
                foreach($hostName in @('Microsoft.Outlook.Explorer','Microsoft.Outlook.Mail.Read','Microsoft.Outlook.Mail.Compose','Microsoft.Word.Document')){
                    $ribbonArgs=New-Object 'System.Object[]' 2
                    $ribbonArgs[0]=[string]$hostName
                    $ribbonArgs[1]=$initial.PSObject.BaseObject
                    $xml=[xml]$ribbon.Invoke($null,$ribbonArgs)
                    $button=@($xml.SelectNodes("//*[local-name()='button' and @id='OfficeToolsTree' and @onAction='ShowConversation']"))
                    $expected=if($hostName -eq 'Microsoft.Outlook.Explorer' -or $hostName -eq 'Microsoft.Outlook.Mail.Read'){1}else{0}
                    Demand ($button.Count -eq $expected) "Packaged tree button visibility mismatch: $hostName, tree=$addinValue"
                }
            }
            # Reproduce exact beta034 failure: v2 enabled, experimental flag 0,
            # installed Add-in beta002. This would fail with Ticker beta013.
            [IO.File]::WriteAllText((Join-Path $scratch 'settings.v2.txt'),$on)
            $reg.DeleteValue('TreePreferenceSchema')
            $reg.SetValue('PackageVersion','1.1.0-beta002')
            $reg.SetValue('TreeExperimentEnabled',0)
            Demand ([bool]$registered.Invoke($null,$registryArgs)) 'Regression: beta002 worker denied despite enabled v2 settings'
            $reg.SetValue('PackageVersion','1.1.0')
            Demand (![bool]$registered.Invoke($null,$registryArgs)) 'Missing standard capability must not fall through to legacy flag'
            $reg.SetValue('TreePreferenceSchema',2)
            $reg.SetValue('PackageVersion','1.1.0')
            Demand ([bool]$registered.Invoke($null,$registryArgs)) 'Known preference capability must survive package version changes'
            $old=$root.CreateSubKey('Software\Microsoft\Office\Outlook\Addins\NikaS.OutlookMailTicker.Addin')
            try{
                $old.SetValue('LoadBehavior',0)
                Demand (![bool]$registered.Invoke($null,$registryArgs)) 'Conflicting legacy registration accepted'
            }finally{$old.Dispose()}
            $root.DeleteSubKeyTree('Software\Microsoft\Office\Outlook\Addins\NikaS.OutlookMailTicker.Addin')
            $reg.SetValue('LoadBehavior',0)
            Demand (![bool]$registered.Invoke($null,$registryArgs)) 'Disabled registration accepted'
            $reg.SetValue('LoadBehavior',3)
            $reg.SetValue('TreePreferenceSchema',99)
            Demand (![bool]$registered.Invoke($null,$registryArgs)) 'Unknown preference capability accepted'
        }finally{$reg.Dispose()}
    }finally{
        $root.Dispose()
        [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($keyPath,$false)
        Remove-Item -LiteralPath $scratch -Recurse -Force
    }
    Write-Host 'Add-in and Ticker agree on standard preference, actual isolated registry authorization, beta002 regression and future schema compatibility.'
}
function Verify-Binaries([string]$root,[bool]$Negative=$false) {
    $launcher=Join-Path $root 'OfficeLauncher.exe'
    $setup=Join-Path $root 'Extensions/Office Tools Add-in/OfficeToolsAddinSetup.exe'
    $ticker=Join-Path $root 'Apps/Office Mail Ticker'
    $agenda=Join-Path $root 'Apps/Office Agenda'
    $assembly=[Reflection.Assembly]::Load([IO.File]::ReadAllBytes($launcher))
    $extensions=$assembly.GetType('OfficeTools.OfficeExtensions',$true)
    $conversation=$assembly.GetType('OfficeTools.ConversationExtension',$true)
    $manager=$assembly.GetType('OfficeTools.OutlookManager',$true)
    $outlook=Read-Module $setup 'Outlook'
    $word=Read-Module $setup 'Word'
    # Actual compiled runtime methods; no dummy hashes, live Office registration, COM startup or Outlook access.
    Call-Static $extensions 'VerifyPackageAt' @($root) | Out-Null
    Call-Static $conversation 'VerifyPackageAt' @($root) | Out-Null
    foreach($module in @($outlook,$word)) {
        Call-Static $module 'VerifyTreePackageAt' @($ticker) | Out-Null
        Call-Static $module 'VerifyAgendaPackageAt' @($agenda) | Out-Null
    }
    $av=[Diagnostics.FileVersionInfo]::GetVersionInfo((Join-Path $agenda 'OfficeAgenda.exe')).ProductVersion
    $tv=[Diagnostics.FileVersionInfo]::GetVersionInfo((Join-Path $ticker 'OfficeMailTicker.exe')).ProductVersion
    Demand ([bool](Call-Static $manager 'CompatibleAgendaVersion' @($av))) "Launcher rejects Agenda version $av"
    Demand ([bool](Call-Static $manager 'CompatibleTickerVersion' @($tv))) "Launcher rejects Ticker version $tv"
    Demand (($av -split '\+')[0] -eq $lock.components[0].version) 'Wrong Agenda candidate version'
    Demand ($tv -eq $lock.components[1].version) 'Wrong Ticker candidate version'
    Demand ([Diagnostics.FileVersionInfo]::GetVersionInfo($setup).ProductVersion -eq $lock.components[2].version) 'Wrong Add-in candidate version'
    Demand ([Diagnostics.FileVersionInfo]::GetVersionInfo($launcher).ProductVersion -eq $lock.bundle) 'Wrong Launcher candidate version'
    if($Negative) {
        Verify-TreePreference $outlook $ticker (Join-Path $work 'preference-test')
        $tests=@(
            @{Path=(Join-Path $ticker 'OfficeMailTicker.exe');Type=$outlook;Method='VerifyTreePackageAt';Arg=$ticker;Launcher=$conversation},
            @{Path=(Join-Path $ticker 'OfficeMailTicker.Addin.dll');Type=$outlook;Method='VerifyTreePackageAt';Arg=$ticker;Launcher=$conversation},
            @{Path=(Join-Path $ticker 'OfficeMailTicker.exe.config');Type=$outlook;Method='VerifyTreePackageAt';Arg=$ticker;Launcher=$conversation},
            @{Path=(Join-Path $ticker 'OfficeMailTicker.integrity');Type=$outlook;Method='VerifyTreePackageAt';Arg=$ticker;Launcher=$conversation},
            @{Path=(Join-Path $agenda 'OfficeAgenda.exe');Type=$outlook;Method='VerifyAgendaPackageAt';Arg=$agenda;Launcher=$null}
        )
        foreach($test in $tests) {
            $bytes=[IO.File]::ReadAllBytes($test.Path)
            $name=[IO.Path]::GetFileName($test.Path)
            try {
                [IO.File]::WriteAllBytes($test.Path,([byte[]]($bytes+0x42)))
                $failure=$null
                try { Call-Static $test.Type $test.Method @($test.Arg) | Out-Null } catch { $failure=$_.Exception.GetBaseException().Message }
                Demand ($failure -and $failure.Contains($name)) "Tampered file not rejected by Add-in with filename: $name"
                if($null -ne $test.Launcher) {
                    $failure=$null
                    try { Call-Static $test.Launcher 'VerifyPackageAt' @($root) | Out-Null } catch { $failure=$_.Exception.GetBaseException().Message }
                    Demand ($failure -and $failure.Contains($name)) "Tampered file not rejected by Launcher with filename: $name"
                }
                Write-Host "Rejected deliberately altered $name"
            } finally { [IO.File]::WriteAllBytes($test.Path,$bytes) }
        }
        # Test a changed installer in an independent directory, leaving the verified package untouched.
        $badRoot=Join-Path $work 'bad-installer'
        $badDest=Join-Path $badRoot 'Extensions/Office Tools Add-in'
        New-Item $badDest -ItemType Directory -Force | Out-Null
        $bad=Join-Path $badDest 'OfficeToolsAddinSetup.exe'
        [IO.File]::WriteAllBytes($bad,([byte[]]([IO.File]::ReadAllBytes($setup)+0x42)))
        $failure=$null
        try { Call-Static $extensions 'VerifyPackageAt' @($badRoot) | Out-Null } catch { $failure=$_.Exception.GetBaseException().Message }
        Demand ($failure -and $failure.Contains('OfficeToolsAddinSetup.exe')) 'Tampered installer accepted'
        Write-Host 'Rejected deliberately altered OfficeToolsAddinSetup.exe'
    }
    Write-Host 'Runtime bundle verifiers passed: Launcher, Agenda, Mail Ticker, Outlook and Word payloads.'
}
foreach($c in $lock.components) {
    Demand ($c.ci_result -eq 'success') "Unverified component: $($c.repo)"
    $zip=Join-Path $inputs $c.file
    Demand ((Hash $zip) -eq $c.sha) "CI archive hash mismatch: $($c.file)"
    $dest=Join-Path $work $c.repo
    Unpack $zip $dest
    switch($c.repo) {
        'office-agenda' { Copy-Contents "$dest/publish-compact" "$stage/Apps/Office Agenda"; Copy-Item "$dest/README.txt","$dest/LICENSE" "$stage/Apps/Office Agenda" }
        'office-mail-ticker' { Copy-Contents $dest "$stage/Apps/Office Mail Ticker" }
        'office-link' { Copy-Contents $dest "$stage/Extensions/Office Tools Add-in" }
        default { throw "Unknown candidate $($c.repo)" }
    }
}
$launchDir=Join-Path $work 'launcher'
Unpack $launcherZip $launchDir
Copy-Contents $launchDir $stage
Copy-Contents "$repo/Sound" "$stage/Sound"
Copy-Item "$repo/ci/README_PORTABLE_RU.txt" $stage
Copy-Item "$repo/ci/ROADMAP-v1.1.md" "$stage/ROADMAP-v1.1.md"
Copy-Item "$repo/ci/CODE_REVIEW_beta038.md" "$stage/CODE_REVIEW_beta038.md"
Verify-Binaries $stage $true
# Verify again after restoration before creating the user-facing archive.
Verify-Binaries $stage
$event=Get-Content $env:GITHUB_EVENT_PATH -Raw | ConvertFrom-Json
$head=$env:GITHUB_SHA
if($env:GITHUB_EVENT_NAME -eq 'pull_request'){ $head=$event.pull_request.head.sha }
$manifest=[ordered]@{
    bundle=$lock.bundle
    input_commit=$lock.input_commit
    ui="1.2"
    agenda_runtime=[ordered]@{included=$false;framework='Microsoft.WindowsDesktop.App';architecture='x64';minimum='10.0.15';major_minor='10.0'}
    components=@($lock.components)+@([ordered]@{
        repo='office-tools-platform'; pr=$(if($env:GITHUB_EVENT_NAME -eq "pull_request"){$event.number}else{$null}); head=$head; run=$env:GITHUB_RUN_ID
        version=$lock.bundle; launcher_zip_sha256=(Hash $launcherZip)
        ci_url="https://github.com/$env:GITHUB_REPOSITORY/actions/runs/$env:GITHUB_RUN_ID"
    })
    compatibility_gate='compiled runtime verification of all four components; preference migration, actual isolated registry authorization, beta002 regression and packaged ribbon visibility; deliberate corruption rejected; final ZIP readback'
}
$manifest | ConvertTo-Json -Depth 10 | Set-Content "$stage/BUILD-MANIFEST.json" -Encoding UTF8
$rows=Get-ChildItem $stage -File -Recurse | Sort-Object FullName | ForEach-Object {
    $rel=$_.FullName.Substring($stage.Length+1).Replace('\','/')
    "$(Hash $_.FullName)  $rel"
}
$rows | Set-Content "$stage/SHA256SUMS.txt" -Encoding UTF8
$output=Join-Path $repo "build/OfficeTools_$($lock.bundle)_win-x64.zip"
Compress-Archive -Path "$stage/*" -DestinationPath $output -Force
$readback=Join-Path $work 'readback'
Unpack $output $readback
$check=Get-Content "$readback/SHA256SUMS.txt"
Demand ((Get-ChildItem $readback -Recurse -File).Count -eq $check.Count+1) 'Final ZIP unexpected file count'
foreach($line in $check) {
    $parts=$line -split '  ',2
    Demand ((Hash (Join-Path $readback $parts[1])) -eq $parts[0]) "Final ZIP readback mismatch: $($parts[1])"
}
Verify-Binaries $readback
Write-Host "Verified complete archive: $output SHA-256 $(Hash $output)"

# Package only a fresh directory. Never merge into an installed profile.
$portable=Join-Path $work 'portable'
$root=Join-Path $portable 'Office Tools'
New-Item $root -ItemType Directory | Out-Null
foreach($item in 'Extensions','Sound','OfficeLauncher.exe','OfficeLauncher.exe.config','LICENSE','BUILD-MANIFEST.json'){
    Copy-Item -LiteralPath (Join-Path $readback $item) -Destination $root -Recurse
}
$appFolder=Join-Path $root 'Apps'
New-Item $appFolder -ItemType Directory | Out-Null
Copy-Item "$readback/Apps/Office Agenda" $appFolder -Recurse
$selectedTicker=Join-Path $appFolder 'Office Mail Ticker'
New-Item $selectedTicker -ItemType Directory | Out-Null
foreach($file in 'OfficeMailTicker.exe','OfficeMailTicker.exe.config','OfficeMailTicker.Addin.dll','OfficeMailTicker.integrity','README.txt','LICENSE'){
    Copy-Item -LiteralPath "$readback/Apps/Office Mail Ticker/$file" $selectedTicker
}
$ext=Join-Path $root 'Extensions/Office Tools Add-in'
$setup=Join-Path $ext 'OfficeToolsAddinSetup.exe'
Demand ((Hash $setup) -eq $lock.setup_sha) 'Setup digest'
$payload=[Reflection.Assembly]::Load([IO.File]::ReadAllBytes($setup))
foreach($name in 'OfficeTools.Addin.Word.dll','OfficeTools.Addin.Outlook.dll','OfficeToolsAddinSettings.exe','OfficeToolsAddinSettings.exe.config'){
    $stream=$payload.GetManifestResourceStream($name)
    Demand ($null -ne $stream) "Missing setup resource $name"
    $target=[IO.File]::Open((Join-Path $ext $name),'CreateNew')
    try{$stream.CopyTo($target)}finally{$target.Dispose();$stream.Dispose()}
}
Copy-Item "$repo/ci/README_PORTABLE_RU.txt" $root
Copy-Item "$repo/ci/README_PORTABLE_RU.txt" "$portable/README_РУС.txt"
function Write-Sums($dir){
    Get-ChildItem $dir -File -Recurse | Sort-Object FullName | ForEach-Object {
        $rel=$_.FullName.Substring($dir.Length+1).Replace('\','/')
        "$(Hash $_.FullName)  $rel"
    } | Set-Content "$dir/SHA256SUMS.txt" -Encoding UTF8
}
foreach($component in $manifest.components){
    $name=$component.repo
    $source=if($name -eq 'office-tools-platform'){$repo}else{"$repo/review/$name"}
    Demand ((git -C $source rev-parse HEAD) -eq $component.head) "Unexpected source revision $name"
}
Write-Sums $root
Write-Sums $portable
$output=Join-Path $repo "build/OfficeTools_$($lock.bundle)_win-x64_portable.zip"
[IO.Compression.ZipFile]::CreateFromDirectory($portable,$output)
$final=Join-Path $work 'final'
[IO.Compression.ZipFile]::ExtractToDirectory($output,$final)
$actual=Join-Path $final 'Office Tools'
foreach($dir in $final,$actual){
    $check=Get-Content "$dir/SHA256SUMS.txt" -Encoding UTF8
    Demand ((Get-ChildItem $dir -File -Recurse).Count -eq $check.Count+1) 'Portable count mismatch'
    foreach($line in $check){
        $parts=$line -split '  ',2
        Demand ((Hash (Join-Path $dir $parts[1])) -eq $parts[0]) "Portable hash mismatch $line"
    }
}
Demand (@(Get-ChildItem $final -File -Recurse -Filter '*setup*.exe').Count -eq 1) 'Unexpected installer'
Demand ((Hash "$actual/Extensions/Office Tools Add-in/OfficeToolsAddinSetup.exe") -eq $lock.setup_sha) 'Service installer missing'
Demand ((Hash "$actual/Apps/Office Agenda/OfficeAgenda.exe") -eq $lock.agenda_exe_sha) 'Agenda digest'
$waves=@(Get-ChildItem "$actual/Sound" -Filter '*.wav')
Demand ($waves.Count -eq 4) 'WAV count'
foreach($line in (Get-Content "$actual/Sound/SHA256SUMS.txt")){
    $pair=$line -split '  ',2
    Demand ((Hash (Join-Path "$actual/Sound" $pair[1])) -eq $pair[0]) "Preset changed $line"
}
Verify-Binaries $actual
Demand (!(Test-Path "$actual/Runtime") -and !(Test-Path "$final/Для СБ")) 'Portable contains extra directories'
$excluded=@(Get-ChildItem $final -File -Recurse | Where-Object {
    $_.Extension -in '.zip','.cs','.csproj','.sln','.msi' -or
    $_.Name -in 'dotnet.exe','coreclr.dll','hostfxr.dll','System.Windows.Forms.dll'
})
Demand ($excluded.Count -eq 0) 'Portable contains runtime or source files'
# Both packaged viewers must prefer the add-in order over an older Ticker save.
$fixture=Join-Path $work 'tree-order-check'
New-Item $fixture -ItemType Directory | Out-Null
$legacyOrder=Join-Path $fixture 'options.txt'
$addinOrder=Join-Path $fixture 'conversation-fields.v1.txt'
Set-Content -LiteralPath $legacyOrder -Value 'ConversationFieldOrder=Subject,Received,Sender'
Set-Content -LiteralPath $addinOrder -Value 'Folder,Received,HiddenSender,Subject'
foreach($viewer in @(
    @{path="$actual/Apps/Office Mail Ticker/OfficeMailTicker.exe"; type='OutlookMailTicker.ConversationFields'},
    @{path="$actual/Extensions/Office Tools Add-in/OfficeTools.Addin.Outlook.dll"; type='OfficeTools.Unified.Tree.ConversationFields'}
)){
    $model=[Reflection.Assembly]::Load([IO.File]::ReadAllBytes($viewer.path)).GetType($viewer.type,$true)
    $flags=[Reflection.BindingFlags]'Static,NonPublic'
    $legacy=$model.GetMethod('ReadSavedOrder',$flags).Invoke($null,[object[]]@([string]$legacyOrder))
    Demand (($legacy -join ',') -eq 'Subject,Received,Sender') 'Legacy tree order was lost'
    $params=New-Object 'System.Object[]' 2
    $params[0]=[string]$addinOrder
    $params[1]=[Management.Automation.LanguagePrimitives]::ConvertTo($legacy,$model.GetMethod('ReadSavedOrder',$flags).ReturnType)
    $order=$model.GetMethod('ReadEffectiveOrder',$flags).Invoke($null,$params)
    Demand (($order -join ',') -eq 'Folder,Received,HiddenSender,Subject') 'Viewer rejects the order saved by the add-in'
    $params=New-Object 'System.Object[]' 5
    $params[0]=[Management.Automation.LanguagePrimitives]::ConvertTo($order,$model.GetMethod('ReadEffectiveOrder',$flags).ReturnType)
    $params[1]='Sender'
    $params[2]=[datetime]'2026-12-25T13:00:00'
    $params[3]='Subject'
    $params[4]='Folder'
    $caption=$model.GetMethod('Format',$flags).Invoke($null,$params)
    Demand ($caption -eq 'Folder · 25.12.2026 13:00 · Subject') 'Viewer field placement or visibility is incorrect'
}
Write-Host 'Both Portable tree viewers preferred the add-in field order over the legacy order'
Write-Host "Verified Portable SHA-256 $(Hash $output)"

# Exercise the exact extracted Launcher in a clean hosted runner's Documents folder.
Demand ($env:GITHUB_ACTIONS -eq 'true' -and $env:RUNNER_ENVIRONMENT -eq 'github-hosted') 'Smoke requires hosted Windows'
$docs=[Environment]::GetFolderPath('MyDocuments')
Demand (![string]::IsNullOrWhiteSpace($docs)) 'No Documents folder'
$homePath=Join-Path $docs 'Office Tools'
Demand ((Get-Content "$env:RUNNER_TEMP/office-clean-profile.txt") -eq $docs) 'Expected fresh CI profile before tests'
if(Test-Path $homePath){
    # Only the preceding tests ran since Build.ps1 recorded a clean hosted profile.
    [IO.Directory]::Move($homePath, (Join-Path $docs ("OfficeTools-checks-"+[Guid]::NewGuid().ToString("N"))))
}
Demand (!(Test-Path $homePath)) 'Will not overwrite existing user files'
Copy-Item $actual $homePath -Recurse
$app=Join-Path $homePath 'OfficeLauncher.exe'
$process=Start-Process $app -WorkingDirectory $homePath -PassThru
try {
    Start-Sleep 3
    Demand (!$process.HasExited) 'Portable startup failed'
    $second=Start-Process $app -WorkingDirectory $homePath -PassThru
    Demand ($second.WaitForExit(15000)) 'Second launch did not signal first instance'
    for($i=0;$i -lt 100;$i++){
        $process.Refresh()
        if($process.MainWindowHandle -ne 0){break}
        Start-Sleep -Milliseconds 150
    }
    Demand ($process.MainWindowHandle -ne 0 -and $process.Responding -and $process.MainWindowTitle -match 'Launcher') "Launcher not responsive: $($process.MainWindowTitle)"
    Write-Host "Portable launch and reveal: $($process.MainWindowTitle)"
} finally {
    if(!$process.HasExited){$process.Kill();$process.WaitForExit()}
}


# Run the exact compact Agenda extracted from the Portable with a runtime staged
# outside both the package and the simulated user installation.
$external=Join-Path $work 'ci-dependencies'
$runtime=& "$repo/runtime/Deploy-Runtime.ps1" -Root $external -Archive "$work/desktop.zip" -CoreArchive "$work/core.zip" -Download
Demand (Test-Path "$runtime/dotnet.exe") 'CI runtime unavailable'
$token=[Guid]::NewGuid().ToString('N')
$prefix='Local\OfficeTools.Lifecycle.v2.'+$token
$ready=[Threading.EventWaitHandle]::new($false,[Threading.EventResetMode]::ManualReset,$prefix+'.Ready')
$stop=[Threading.EventWaitHandle]::new($false,[Threading.EventResetMode]::ManualReset,$prefix+'.Stop')
$launch=[Diagnostics.ProcessStartInfo]::new((Join-Path $homePath 'Apps/Office Agenda/OfficeAgenda.exe'))
$launch.UseShellExecute=$false
$launch.EnvironmentVariables['OFFICE_TOOLS_LIFECYCLE_TOKEN']=$token
$launch.EnvironmentVariables['OFFICE_TOOLS_LAUNCHER_PID']=[string]$PID
$launch.EnvironmentVariables['OFFICE_TOOLS_LAUNCHER_START']=[string](Get-Process -Id $PID).StartTime.ToUniversalTime().Ticks
$launch.EnvironmentVariables['DOTNET_ROOT']=$runtime
$launch.EnvironmentVariables['DOTNET_ROOT_X64']=$runtime
$process=[Diagnostics.Process]::Start($launch)
try {
    Demand ($ready.WaitOne(25000) -and !$process.HasExited) 'Portable Agenda did not start'
    $stop.Set() | Out-Null
    Demand ($process.WaitForExit(15000) -and $process.ExitCode -eq 0) 'Portable Agenda did not stop cleanly'
    Write-Host 'Portable Agenda started and stopped with separately staged CI runtime'
} finally {
    if(!$process.HasExited){$process.Kill();$process.WaitForExit()}
    $process.Dispose();$ready.Dispose();$stop.Dispose()
}

# Verify real Launcher IPC and orphan cleanup with the exact packaged binaries.
$ciRuntimeParent=Join-Path $homePath 'Runtime/dotnet'
New-Item $ciRuntimeParent -ItemType Directory -Force | Out-Null
Copy-Item -LiteralPath $runtime -Destination $ciRuntimeParent -Recurse
$launcher=Start-Process $app -WorkingDirectory $homePath -PassThru
$clients=@()
try {
    Start-Sleep 3
    $module=Read-Module "$homePath/Extensions/Office Tools Add-in/OfficeToolsAddinSetup.exe" 'Outlook'
    $flags=[Reflection.BindingFlags]'Static,NonPublic'
    $open=$module.GetMethod('OpenAgenda',$flags)
    $send=$module.GetMethod('SendManagedCommand',$flags)
    Demand ($null -ne $open -and $null -ne $send) 'Add-in Launcher IPC missing'
    $null=$open.Invoke($null,@())
    $args1=New-Object 'System.Object[]' 1
    $args1[0]='ticker'
    $null=$send.Invoke($null,$args1)
    foreach($spec in @(@{Name='OfficeAgenda';Path="$homePath/Apps/Office Agenda/OfficeAgenda.exe"},@{Name='OfficeMailTicker';Path="$homePath/Apps/Office Mail Ticker/OfficeMailTicker.exe"})){
        $child=$null
        for($i=0;$i -lt 100;$i++){
            $child=Get-Process -Name $spec.Name -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq [IO.Path]::GetFullPath($spec.Path) } | Select-Object -First 1
            if($child){break}
            Start-Sleep -Milliseconds 150
        }
        Demand ($null -ne $child -and !$child.HasExited) "Managed module did not launch: $($spec.Name)"
        $null=$child.Handle
        $clients+=@($child)
    }
    Start-Sleep -Seconds 2
    Demand (@($clients | Where-Object {$_.HasExited}).Count -eq 0) 'Managed modules exited prematurely'
    # CI-only simulated unexpected Launcher loss. No user's work or Outlook is modified.
    $launcher.Kill();$launcher.WaitForExit()
    foreach($child in $clients){
        Demand ($child.WaitForExit(20000) -and $child.ExitCode -eq 0) 'Managed module did not shut down after owner loss'
    }
    Write-Host 'Real packaged Launcher started Agenda (via Add-in) and Ticker (IPC); both stopped on owner loss.'
} finally {
    if(!$launcher.HasExited){$launcher.Kill();$launcher.WaitForExit()}
    foreach($child in $clients){if(!$child.HasExited){$child.Kill();$child.WaitForExit()};$child.Dispose()}
    $launcher.Dispose()
}
