<#
.SYNOPSIS
    Microsoft Office / 365 / Project / Visio interactive removal helper (zh-TW / en-US).
.DESCRIPTION
    Scans installed Office products (C2R, MSI, Store/Appx) and removes a selected product
    or all products using Microsoft's official GetHelpCmd.exe (OfficeScrubScenario).
    -ScanOnly : read-only inventory, then exit 0.
    -DryRun   : print the exact commands, never close processes / download / uninstall.
    -NoRun    : load functions only (for tests).
    Requires Windows 10 / 11 and built-in Windows PowerShell 5.1.
#>
[CmdletBinding()]
param(
    [ValidateSet('Auto', 'zh-TW', 'en-US')]
    [string]$Lang = 'Auto',

    [switch]$ScanOnly,

    [switch]$DryRun,

    [switch]$NoRun
)

$ScriptUrl = "https://raw.githubusercontent.com/robert820/office-product-removal-tool/main/OfficeRemovalTool.ps1"
$GetHelpZipUrl = 'https://aka.ms/SaRA_EnterpriseVersionFiles'
$GetHelpFallbackUri = 'ms-contact-support:///?ActivationType=2&Context=OfficeUninstall'
$GuidRegex = '^\{[0-9A-Fa-f]{8}-([0-9A-Fa-f]{4}-){3}[0-9A-Fa-f]{12}\}$'
$OfficeProcessNames = @('winword', 'excel', 'powerpnt', 'outlook', 'onenote', 'onenotem', 'msosync', 'msaccess', 'mspub', 'visio', 'winproj', 'lync')

# ---------------------------------------------------------------- localization
function ConvertFrom-UnicodeEscape {
    param([string]$Text)
    return [regex]::Replace($Text, '\\u([0-9a-fA-F]{4})', { param($m) [char][Convert]::ToInt32($m.Groups[1].Value, 16) })
}

function Get-MessageTable {
    param([ValidateSet('zh-TW', 'en-US')][string]$Language)
    if ($Language -eq 'zh-TW') {
        $tbl = @{
            WindowTitle    = '\u8acb\u52ff\u9ede\u64ca\u6b64\u4e3b\u63a7\u53f0\u8996\u7a97\u5167\u90e8\uff08\u6703\u66ab\u505c\u57f7\u884c\uff09'
            Banner         = 'Microsoft Office \u4e92\u52d5\u5f0f\u79fb\u9664\u5de5\u5177'
            OsLine         = '\u4f5c\u696d\u7cfb\u7d71: {0} / \u67b6\u69cb: {1} / \u4ecb\u9762\u8a9e\u7cfb: {2}'
            Warnings       = '\u6383\u63cf\u8b66\u544a\uff08\u4e0d\u5f71\u97ff\u5176\u4ed6\u4f86\u6e90\u7684\u7d50\u679c\uff09:'
            PartialNote    = '\u76ee\u524d\u975e\u7cfb\u7d71\u7ba1\u7406\u54e1\uff0cHKLM\uff0f\u6240\u6709\u4f7f\u7528\u8005\u7684 Store \u5957\u4ef6\u53ef\u80fd\u53ea\u6709\u90e8\u5206\u53ef\u898b\u3002'
            NoItems        = '\u672a\u5075\u6e2c\u5230\u5df2\u5b89\u88dd\u7684 Office \u7522\u54c1\u3002'
            ColIndex       = '\u7de8\u865f'
            ColType        = '\u985e\u578b'
            ColName        = '\u7522\u54c1\u540d\u7a31'
            ColVersion     = '\u7248\u672c'
            ColArch        = '\u67b6\u69cb'
            MenuSingle     = '[1-{0}] \u79fb\u9664\u55ae\u4e00\u7522\u54c1'
            MenuAll        = '[A] \u5b8c\u6574\u6df1\u5ea6\u79fb\u9664\uff08Microsoft \u5b98\u65b9 GetHelpCmd\uff0c\u6703\u79fb\u9664\u6240\u6709 Office \u7248\u672c\uff09'
            MenuRescan     = '[R] \u91cd\u65b0\u6383\u63cf'
            MenuQuit       = '[Q] \u96e2\u958b'
            Prompt         = '\u8acb\u9078\u64c7'
            InvalidChoice  = '\u7121\u6548\u7684\u9078\u9805\u3002'
            ConfirmSingle  = '\u5373\u5c07\u79fb\u9664: {0} ({1} {2}, {3})\u3002\u7bc4\u570d: \u50c5\u6b64\u7522\u54c1\uff0c\u5171\u7528\u5143\u4ef6\u53ef\u80fd\u53d7\u5f71\u97ff\u3002\u78ba\u5b9a\u55ce\uff1f(Y/N)'
            ConfirmAll     = '\u5373\u5c07\u4ee5 Microsoft \u5b98\u65b9\u5de5\u5177\u79fb\u9664\u96fb\u8166\u4e0a\u300c\u6240\u6709\u300dOffice \u7248\u672c\uff08Microsoft 365\u3001Office\u3001Project\u3001Visio\uff09\u3002\u6b64\u52d5\u4f5c\u7121\u6cd5\u5fa9\u539f\u3002\u78ba\u5b9a\u55ce\uff1f(Y/N)'
            Cancelled      = '\u5df2\u53d6\u6d88\u3002'
            DryRunHeader   = '[DryRun] \u4e0d\u6703\u57f7\u884c\u4efb\u4f55\u52d5\u4f5c\uff0c\u4ee5\u4e0b\u70ba\u5c07\u57f7\u884c\u7684\u6307\u4ee4:'
            ClosingProcs   = '\u6b63\u5728\u95dc\u9589 Office \u7a0b\u5f0f\u2026'
            C2RMissing     = '\u627e\u4e0d\u5230 OfficeClickToRun.exe\uff0c\u8acb\u6539\u7528 [A] \u5b8c\u6574\u6df1\u5ea6\u79fb\u9664\u3002'
            BadGuid        = '\u7522\u54c1\u4ee3\u78bc\u683c\u5f0f\u4e0d\u6b63\u78ba\uff0c\u5df2\u62d2\u7d55\u57f7\u884c: {0}'
            Running        = '\u57f7\u884c\u4e2d: {0}'
            ExitCode       = '\u7d50\u675f\u4ee3\u78bc: {0}'
            AppxRemoving   = '\u6b63\u5728\u79fb\u9664 Microsoft Store \u7248 Office \u5957\u4ef6\u2026'
            Downloading    = '\u6b63\u5728\u5f9e Microsoft \u4e0b\u8f09 GetHelpCmd\u2026'
            SigBad         = 'GetHelpCmd.exe \u6578\u4f4d\u7c3d\u7ae0\u9a57\u8b49\u5931\u6557\uff0c\u5df2\u505c\u6b62\u4f7f\u7528\u3002'
            ScrubFailed    = '\u5b98\u65b9\u6e05\u9664\u5de5\u5177\u5931\u6557: {0}\u3002\u6539\u70ba\u958b\u555f Windows \u5167\u5efa\u300c\u53d6\u5f97\u5354\u52a9\u300d\u7591\u96e3\u6392\u89e3\u3002'
            OfficeRunning06 = '\u5075\u6e2c\u5230\u5c1a\u6709 Office \u7a0b\u5f0f\u672a\u95dc\u9589\uff08\u4ee3\u78bc 06\uff09\uff0c\u8acb\u624b\u52d5\u95dc\u9589\u6240\u6709 Office \u8996\u7a97\u5f8c\u91cd\u8a66\u3002'
            GetHelp2024Note = '\u63d0\u9192\uff1a\u5fae\u8edf\u8996\u7a97\u7248\u300c\u53d6\u5f97\u5354\u52a9\u300d\u76ee\u524d\u4e0d\u652f\u63f4\u79fb\u9664 Office 2024\uff0c\u82e5\u70ba Office 2024 \u8acb\u78ba\u8a8d\u7db2\u8def\u66a2\u901a\u5f8c\u91cd\u8dd1\u8173\u672c\u3002'
            ScrubDone      = '\u5b98\u65b9\u6e05\u9664\u5de5\u5177\u5df2\u5b8c\u6210\u3002'
            BgWaitStart    = '\u5fae\u8edf\u80cc\u666f\u79fb\u9664\u5f15\u64ce\u6b63\u5728\u57f7\u884c\u4e2d\uff0c\u7b49\u5f85\u6e05\u9664\u5b8c\u6210...'
            BgWaitTick     = '\u5df2\u7b49\u5f85 {0} \u79d2\uff0c\u5269\u9918\u9805\u76ee: {1}'
            BgWaitDone     = '\u80cc\u666f\u79fb\u9664\u5df2\u5b8c\u6210\uff0c\u6240\u6709 Office \u9805\u76ee\u5df2\u6b78\u96f6\u3002'
            BgWaitTimeout  = '\u7b49\u5f85\u903e\u6642\uff08600 \u79d2\uff09\u4ecd\u6709 {0} \u9805\u6b98\u7559\uff0c\u8acb\u7a0d\u5019\u6216\u91cd\u958b\u6a5f\u5f8c\u518d\u6aa2\u67e5\u3002'
            OdtFallback    = '\u539f\u751f\u79fb\u9664\u5f8c\u4ecd\u6709 {0} \u9805\u6b98\u7559\uff0c\u6539\u7528 Microsoft \u5b98\u65b9 ODT \u9032\u884c\u6e05\u9664\u2026'
            GetHelpStarted = '\u5df2\u555f\u52d5 Microsoft GetHelp \u79fb\u9664\u7a0b\u5e8f\uff0c\u5efa\u8b70\u91cd\u65b0\u958b\u6a5f\u5f8c\u518d\u6b21\u6383\u63cf\u78ba\u8a8d\u3002'
            ExpiryNote     = '\u6ce8\u610f: GetHelpCmd.exe \u6bcf\u7248\u7d04 90 \u5929\u5230\u671f\uff1b\u82e5\u5931\u6557\u8acb\u6539\u7528 Windows\u300c\u53d6\u5f97\u5354\u52a9\u300d\u3002'
            RebootPrompt   = '\u5efa\u8b70\u91cd\u65b0\u555f\u52d5\u96fb\u8166\u4ee5\u5b8c\u6210\u79fb\u9664\u3002\u8981\u73fe\u5728\u91cd\u65b0\u555f\u52d5\u55ce\uff1f(Y/N)'
            ElevateFailed  = '\u9700\u8981\u7cfb\u7d71\u7ba1\u7406\u54e1\u6b0a\u9650\uff0c\u4f46 UAC \u88ab\u53d6\u6d88\u6216\u5931\u6557\u3002'
            Elevating      = '\u9700\u8981\u7cfb\u7d71\u7ba1\u7406\u54e1\u6b0a\u9650\uff0c\u6b63\u5728\u8981\u6c42 UAC \u63d0\u5347\u2026'
            ScanOnlyDone   = '\u6383\u63cf\u5b8c\u6210\uff08\u552f\u8b80\uff09\u3002'
            Goodbye        = '\u518d\u898b\u3002'
        }
        foreach ($k in @($tbl.Keys)) { $tbl[$k] = ConvertFrom-UnicodeEscape $tbl[$k] }
        return $tbl
    }
    return @{
        WindowTitle    = 'Do not click inside this console window (it pauses execution)'
        Banner         = 'Microsoft Office Interactive Removal Tool'
        OsLine         = 'OS: {0} / Architecture: {1} / UI culture: {2}'
        Warnings       = 'Scan warnings (other sources are still shown):'
        PartialNote    = 'Not running as administrator: HKLM / all-users Store packages may be only partially visible.'
        NoItems        = 'No installed Office products detected.'
        ColIndex       = 'No.'
        ColType        = 'Type'
        ColName        = 'Product'
        ColVersion     = 'Version'
        ColArch        = 'Arch'
        MenuSingle     = '[1-{0}] Remove a single product'
        MenuAll        = '[A] Full deep removal (Microsoft official GetHelpCmd, removes ALL Office versions)'
        MenuRescan     = '[R] Rescan'
        MenuQuit       = '[Q] Quit'
        Prompt         = 'Select'
        InvalidChoice  = 'Invalid choice.'
        ConfirmSingle  = 'About to remove: {0} ({1} {2}, {3}). Scope: this product only; shared components may be affected. Continue? (Y/N)'
        ConfirmAll     = 'About to remove ALL Office versions (Microsoft 365, Office, Project, Visio) using Microsoft''s official tool. This cannot be undone. Continue? (Y/N)'
        Cancelled      = 'Cancelled.'
        DryRunHeader   = '[DryRun] Nothing will be executed. Commands that would run:'
        ClosingProcs   = 'Closing Office processes...'
        C2RMissing     = 'OfficeClickToRun.exe not found. Use [A] Full deep removal instead.'
        BadGuid        = 'Product code is malformed; refusing to run: {0}'
        Running        = 'Running: {0}'
        ExitCode       = 'Exit code: {0}'
        AppxRemoving   = 'Removing Microsoft Store Office packages...'
        Downloading    = 'Downloading GetHelpCmd from Microsoft...'
        SigBad         = 'GetHelpCmd.exe signature verification failed; not using it.'
        ScrubFailed    = 'Official scrub tool failed: {0}. Opening the built-in Windows Get Help troubleshooter instead.'
        OfficeRunning06 = 'Office processes are still running (exit code 06). Please close all Office windows manually and try again.'
        GetHelp2024Note = 'Note: The Windows Get Help app does not currently support removing Office 2024. For Office 2024, ensure your internet connection works and re-run this script.'
        ScrubDone      = 'Official scrub tool finished.'
        BgWaitStart    = 'Microsoft background removal engine is running, waiting for cleanup to complete...'
        BgWaitTick     = 'Waited {0}s, remaining items: {1}'
        BgWaitDone     = 'Background removal completed; 0 Office items remaining.'
        BgWaitTimeout  = 'Timed out after 600s with {0} item(s) remaining; please wait a moment or restart and re-check.'
        OdtFallback    = '{0} item(s) still remaining after native removal; running Microsoft official ODT cleanup...'
        GetHelpStarted = 'Microsoft GetHelp removal has been triggered; please restart your PC and rescan to confirm.'
        ExpiryNote     = 'Note: each GetHelpCmd.exe build expires after about 90 days; if it fails use Windows Get Help.'
        RebootPrompt   = 'A restart is recommended to finish removal. Restart now? (Y/N)'
        ElevateFailed  = 'Administrator rights are required but UAC was cancelled or failed.'
        Elevating      = 'Administrator rights required, requesting UAC elevation...'
        ScanOnlyDone   = 'Scan complete (read-only).'
        Goodbye        = 'Goodbye.'
        }
        foreach ($k in @($tbl.Keys)) { $tbl[$k] = ConvertFrom-UnicodeEscape $tbl[$k] }
        return $tbl
}

function Resolve-UiLanguage {
    param([string]$Requested = 'Auto', [string]$CultureName = [System.Globalization.CultureInfo]::CurrentUICulture.Name)
    if ($Requested -eq 'zh-TW' -or $Requested -eq 'en-US') { return $Requested }
    if ($CultureName -match '^zh-(TW|HK|MO|Hant)') { return 'zh-TW' }
    return 'en-US'
}

function Get-Msg {
    param([string]$Key, [object[]]$FormatArgs)
    $text = $script:Msg[$Key]
    if ($null -eq $text) { return $Key }
    if ($FormatArgs) { return ($text -f $FormatArgs) }
    return $text
}

# ---------------------------------------------------------------- pure core
function Test-MsiProductCode {
    param([string]$Value)
    return ($Value -match $GuidRegex)
}

function Get-ProductDisplayName {
    param([string]$ReleaseId)
    return $ReleaseId
}

# Snapshot = @{ C2R = @(@{ProductReleaseIds;VersionToReport;Platform;ClientCulture});
#               Arp = @(@{PSChildName;DisplayName;Publisher;WindowsInstaller;DisplayVersion;Arch;Source});
#               Appx = @(@{Name;PackageFullName;Version;Architecture;Source}); Warnings = @() }
function Resolve-OfficeInventory {
    param([Parameter(Mandatory)][hashtable]$Snapshot)

    $warnings = New-Object System.Collections.Generic.List[string]
    if ($Snapshot.Warnings) { foreach ($w in $Snapshot.Warnings) { $warnings.Add([string]$w) } }

    $seen = @{}
    $items = New-Object System.Collections.Generic.List[object]
    $add = {
        param($Type, $Name, $Version, $Arch, $TargetId, $Culture, $Source)
        $key = '{0}|{1}|{2}' -f $Type, $TargetId, $Arch
        if ($seen.ContainsKey($key)) { return }
        $seen[$key] = $true
        $items.Add([pscustomobject]@{
                Index = 0; Type = $Type; DisplayName = $Name; Version = $Version
                Arch = $Arch; TargetId = $TargetId; Culture = $Culture; Source = $Source
            })
    }

    # 1. Click-to-Run
    foreach ($c in @($Snapshot.C2R)) {
        if ($null -eq $c) { continue }
        $ver = if ($c.VersionToReport) { [string]$c.VersionToReport } else { 'Unknown' }
        $arch = switch -Regex ([string]$c.Platform) { '^(?i)x64$' { 'x64' } '^(?i)x86$' { 'x86' } '^(?i)arm64$' { 'ARM64' } default { 'Unknown' } }
        $cult = if ($c.ClientCulture) { [string]$c.ClientCulture } else { 'en-us' }
        $src = if ($c.Source) { [string]$c.Source } else { 'HKLM' }
        foreach ($id in ([string]$c.ProductReleaseIds -split ',')) {
            $id = $id.Trim()
            if ($id) { & $add 'C2R' (Get-ProductDisplayName $id) $ver $arch $id $cult $src }
        }
    }

    # 2. MSI
    $exclude = 'MUI|Proof|Components|Update|Runtime|Connector|Viewer|Language|Licensing|Localization|Teams Meeting Add-in|Click-to-Run'
    foreach ($a in @($Snapshot.Arp)) {
        if ($null -eq $a) { continue }
        if ([string]$a.WindowsInstaller -ne '1') { continue }
        if (-not (Test-MsiProductCode ([string]$a.PSChildName))) { continue }
        if ([string]$a.Publisher -notmatch 'Microsoft') { continue }
        $dn = [string]$a.DisplayName
        if ($dn -notmatch 'Microsoft (Office|365|Visio|Project)') { continue }
        if ($dn -match $exclude) { continue }
        $ver = if ($a.DisplayVersion) { [string]$a.DisplayVersion } else { 'Unknown' }
        $arch = if ($a.Arch) { [string]$a.Arch } else { 'Unknown' }
        $src = if ($a.Source) { [string]$a.Source } else { 'HKLM' }
        & $add 'MSI' $dn $ver $arch ([string]$a.PSChildName) '' $src
    }

    # 3. Appx
    foreach ($p in @($Snapshot.Appx)) {
        if ($null -eq $p) { continue }
        $arch = switch -Regex ([string]$p.Architecture) { '(?i)x64|9' { 'x64' } '(?i)x86|^0$' { 'x86' } '(?i)arm64|12' { 'ARM64' } default { 'Unknown' } }
        $src = if ($p.Source) { [string]$p.Source } else { 'Appx(CurrentUser)' }
        $ver = if ($p.Version) { [string]$p.Version } else { 'Unknown' }
        & $add 'Store(Appx)' ([string]$p.Name) $ver $arch ([string]$p.PackageFullName) '' $src
    }

    $i = 0
    foreach ($it in $items) { $i++; $it.Index = $i }
    return [pscustomobject]@{ Items = $items.ToArray(); Warnings = $warnings.ToArray() }
}

function Get-C2RRemovalCommand {
    param([Parameter(Mandatory)]$Item, [Parameter(Mandatory)][string]$ClickToRunPath)
    $culture = if ($Item.Culture) { $Item.Culture } else { 'en-us' }
    $argText = 'scenario=install scenariosubtype=ARP sourcetype=None productstoremove={0}.16_{1}_x-none culture={1} version.16=16.0 DisplayLevel=False forceappshutdown=True' -f $Item.TargetId, $culture
    return [pscustomobject]@{ FilePath = $ClickToRunPath; Arguments = $argText }
}

function Get-MsiRemovalCommand {
    param([Parameter(Mandatory)]$Item)
    if (-not (Test-MsiProductCode ([string]$Item.TargetId))) {
        throw ('Invalid MSI ProductCode: {0}' -f $Item.TargetId)
    }
    return [pscustomobject]@{ FilePath = 'msiexec.exe'; Arguments = ('/x {0} /qb- /norestart' -f $Item.TargetId) }
}

function Get-FullRemovalCommand {
    param([string]$ExePath = 'GetHelpCmd.exe')
    return [pscustomobject]@{ FilePath = $ExePath; Arguments = '-S OfficeScrubScenario -AcceptEula' }
}

function Get-StoreRemovalPlan {
    param([Parameter(Mandatory)]$Item, [bool]$Elevated)
    $allUsers = if ($Elevated) { ' -AllUsers' } else { '' }
    return @(
        ('Remove-AppxPackage -Package {0}{1}' -f $Item.TargetId, $allUsers),
        ('Remove-AppxProvisionedPackage -Online -PackageName <matching provisioned package of {0}>' -f $Item.TargetId)
    )
}

# ---------------------------------------------------------------- live readers
function Get-OsArchitectureName {
    $a = if ($env:PROCESSOR_ARCHITEW6432) { $env:PROCESSOR_ARCHITEW6432 } else { $env:PROCESSOR_ARCHITECTURE }
    switch ($a) { 'AMD64' { 'x64' } 'ARM64' { 'ARM64' } 'x86' { 'x86' } default { [string]$a } }
}

function Test-IsAdministrator {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return ([Security.Principal.WindowsPrincipal]$id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-OfficeSnapshot {
    param([bool]$Elevated)
    $warnings = New-Object System.Collections.Generic.List[string]
    $c2r = New-Object System.Collections.Generic.List[object]
    $arp = New-Object System.Collections.Generic.List[object]
    $appx = New-Object System.Collections.Generic.List[object]
    $osArch = Get-OsArchitectureName
    $arpPath = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'

    foreach ($view in @('Registry64', 'Registry32')) {
        try {
            $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', $view)
            $k = $base.OpenSubKey('SOFTWARE\Microsoft\Office\ClickToRun\Configuration')
            if ($k) {
                $c2r.Add(@{
                        ProductReleaseIds = $k.GetValue('ProductReleaseIds'); VersionToReport = $k.GetValue('VersionToReport')
                        Platform = $k.GetValue('Platform'); ClientCulture = $k.GetValue('ClientCulture'); Source = 'HKLM'
                    })
                $k.Close()
            }
        } catch { $warnings.Add(('C2R {0}: {1}' -f $view, $_.Exception.Message)) }
    }

    $arpSources = @(
        @{ Hive = 'LocalMachine'; View = 'Registry64'; Arch = $(if ($osArch -eq 'x86') { 'x86' } else { 'x64' }); Source = 'HKLM' },
        @{ Hive = 'LocalMachine'; View = 'Registry32'; Arch = 'x86'; Source = 'HKLM' },
        @{ Hive = 'CurrentUser'; View = 'Default'; Arch = 'Unknown'; Source = 'HKCU' }
    )
    foreach ($s in $arpSources) {
        try {
            $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($s.Hive, $s.View)
            $root = $base.OpenSubKey($arpPath)
            if (-not $root) { continue }
            foreach ($name in $root.GetSubKeyNames()) {
                try {
                    $sub = $root.OpenSubKey($name)
                    if (-not $sub) { continue }
                    $arp.Add(@{
                            PSChildName = $name; DisplayName = $sub.GetValue('DisplayName'); Publisher = $sub.GetValue('Publisher')
                            WindowsInstaller = $sub.GetValue('WindowsInstaller'); DisplayVersion = $sub.GetValue('DisplayVersion')
                            Arch = $s.Arch; Source = $s.Source
                        })
                    $sub.Close()
                } catch { $warnings.Add(('ARP {0}\{1}: {2}' -f $s.Source, $name, $_.Exception.Message)) }
            }
        } catch { $warnings.Add(('ARP {0}/{1}: {2}' -f $s.Source, $s.View, $_.Exception.Message)) }
    }

    try {
        $pk = @{ ErrorAction = 'Stop' }
        if ($Elevated) { $pk.AllUsers = $true }
        $scope = if ($Elevated) { 'Appx(AllUsers)' } else { 'Appx(CurrentUser)' }
        foreach ($p in @(Get-AppxPackage @pk | Where-Object { $_.Name -like '*Microsoft.Office.Desktop*' -or $_.Name -like '*Microsoft.MicrosoftOfficeHub*' })) {
            $appx.Add(@{ Name = $p.Name; PackageFullName = $p.PackageFullName; Version = [string]$p.Version; Architecture = [string]$p.Architecture; Source = $scope })
        }
    } catch { $warnings.Add(('Appx: {0}' -f $_.Exception.Message)) }

    return @{ C2R = $c2r.ToArray(); Arp = $arp.ToArray(); Appx = $appx.ToArray(); Warnings = $warnings.ToArray() }
}

function Get-ClickToRunExePath {
    foreach ($root in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if (-not $root) { continue }
        $p = Join-Path $root 'Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe'
        if (Test-Path -LiteralPath $p) { return $p }
    }
    return $null
}

# ---------------------------------------------------------------- actions
function Stop-OfficeProcesses {
    Write-Host (Get-Msg 'ClosingProcs')
    foreach ($n in $OfficeProcessNames) {
        Get-Process -Name $n -ErrorAction SilentlyContinue | ForEach-Object {
            try { $_.CloseMainWindow() | Out-Null; if (-not $_.WaitForExit(5000)) { $_.Kill() } } catch { }
        }
    }
}

function Invoke-ExternalCommand {
    param([Parameter(Mandatory)]$Command)
    Write-Host (Get-Msg 'Running' @(('{0} {1}' -f $Command.FilePath, $Command.Arguments)))
    $proc = Start-Process -FilePath $Command.FilePath -ArgumentList $Command.Arguments -Wait -PassThru
    Write-Host (Get-Msg 'ExitCode' @($proc.ExitCode))
    return $proc.ExitCode
}

function Remove-StoreOfficePackages {
    param([bool]$Elevated, [string]$PackageFullName)
    Write-Host (Get-Msg 'AppxRemoving')
    $pk = @{ ErrorAction = 'SilentlyContinue' }
    if ($Elevated) { $pk.AllUsers = $true }
    $pkgs = @(Get-AppxPackage @pk | Where-Object {
            ($_.Name -like '*Microsoft.Office.Desktop*' -or $_.Name -like '*Microsoft.MicrosoftOfficeHub*') -and
            (-not $PackageFullName -or $_.PackageFullName -eq $PackageFullName)
        })
    foreach ($p in $pkgs) {
        try { if ($Elevated) { Remove-AppxPackage -Package $p.PackageFullName -AllUsers -ErrorAction Stop } else { Remove-AppxPackage -Package $p.PackageFullName -ErrorAction Stop } }
        catch { Write-Warning $_.Exception.Message }
    }
    if ($Elevated) {
        try {
            Get-AppxProvisionedPackage -Online -ErrorAction Stop | Where-Object {
                $_.DisplayName -like '*Microsoft.Office.Desktop*' -or $_.DisplayName -like '*Microsoft.MicrosoftOfficeHub*'
            } | ForEach-Object {
                if (-not $PackageFullName -or $pkgs.Name -contains $_.DisplayName) {
                    Remove-AppxProvisionedPackage -Online -PackageName $_.PackageName -ErrorAction SilentlyContinue | Out-Null
                }
            }
        } catch { Write-Warning $_.Exception.Message }
    }
}

function Invoke-SingleRemoval {
    param([Parameter(Mandatory)]$Item, [bool]$Elevated, [bool]$IsDryRun)
    switch ($Item.Type) {
        'C2R' {
            $exe = Get-ClickToRunExePath
            if (-not $exe) {
                if ($IsDryRun) { $exe = '<ProgramFiles>\Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe' }
                else { Write-Warning (Get-Msg 'C2RMissing'); return }
            }
            $cmd = Get-C2RRemovalCommand -Item $Item -ClickToRunPath $exe
        }
        'MSI' {
            try { $cmd = Get-MsiRemovalCommand -Item $Item } catch { Write-Warning (Get-Msg 'BadGuid' @($Item.TargetId)); return }
        }
        default { $cmd = $null }
    }
    if ($IsDryRun) {
        Write-Host (Get-Msg 'DryRunHeader')
        if ($cmd) { Write-Host ('  "{0}" {1}' -f $cmd.FilePath, $cmd.Arguments) }
        else { Get-StoreRemovalPlan -Item $Item -Elevated $Elevated | ForEach-Object { Write-Host ('  ' + $_) } }
        return
    }
    Stop-OfficeProcesses
    if ($cmd) { [void](Invoke-ExternalCommand -Command $cmd) }
    else { Remove-StoreOfficePackages -Elevated $Elevated -PackageFullName $Item.TargetId }
}

function Test-GetHelpSignature {
    param([string]$Path)
    $sig = Get-AuthenticodeSignature -LiteralPath $Path
    return ($sig.Status -eq 'Valid' -and $sig.SignerCertificate.Subject -match 'Microsoft')
}

function Resolve-OdtDownloadUrl {
    param([string]$PageHtml)
    if (-not $PageHtml) {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $resp = Invoke-WebRequest -Uri 'https://www.microsoft.com/en-us/download/details.aspx?id=49117' -UseBasicParsing -ErrorAction Stop
        $PageHtml = $resp.Content
    }
    $m = [regex]::Match($PageHtml, 'https://download\.microsoft\.com/[^\s"''<>]+officedeploymenttool[^\s"''<>]*\.exe')
    if ($m.Success -and $m.Value -like 'https://download.microsoft.com/*') { return $m.Value }
    return $null
}

function Get-OdtUninstallXmlContent {
    return @"
<Configuration>
  <Remove All="TRUE" />
  <RemoveMSI />
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
</Configuration>
"@
}

function Invoke-OdtFullRemoval {
    $url = Resolve-OdtDownloadUrl
    if (-not $url) { throw 'Failed to resolve official ODT download URL from download.microsoft.com' }
    $tmp = Join-Path $env:TEMP 'office-uninstaller-odt'
    $oldPref = $ProgressPreference
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
        New-Item -ItemType Directory -Path $tmp -Force | Out-Null
        $odtExe = Join-Path $tmp 'officedeploymenttool.exe'
        $ProgressPreference = 'SilentlyContinue'
        Invoke-WebRequest -Uri $url -OutFile $odtExe -UseBasicParsing -ErrorAction Stop
        $ProgressPreference = $oldPref
        if (-not (Test-GetHelpSignature -Path $odtExe)) { throw 'ODT executable signature verification failed' }
        $ext = Start-Process -FilePath $odtExe -ArgumentList ('/quiet /extract:"{0}"' -f $tmp) -Wait -PassThru -NoNewWindow
        if ($ext.ExitCode -ne 0) { throw ('ODT extract failed with exit code {0}' -f $ext.ExitCode) }
        $setupExe = Join-Path $tmp 'setup.exe'
        if (-not (Test-Path -LiteralPath $setupExe)) { throw 'ODT setup.exe not found after extract' }
        $xmlPath = Join-Path $tmp 'uninstall.xml'
        [System.IO.File]::WriteAllText($xmlPath, (Get-OdtUninstallXmlContent), [System.Text.UTF8Encoding]::new($false))
        $proc = Start-Process -FilePath $setupExe -ArgumentList ('/configure "{0}"' -f $xmlPath) -Wait -PassThru -NoNewWindow
        return $proc.ExitCode
    } finally {
        $ProgressPreference = $oldPref
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

function Invoke-FullRemoval {
    param([bool]$Elevated, [bool]$IsDryRun)
    if ($IsDryRun) {
        Write-Host (Get-Msg 'DryRunHeader')
        Write-Host '  Stage 1: Remove-AppxPackage / Remove-AppxProvisionedPackage (Microsoft.Office.Desktop, Microsoft.MicrosoftOfficeHub)'
        Write-Host '  Stage 2: Native C2R (OfficeClickToRun.exe ... version.16=16.0 DisplayLevel=False forceappshutdown=True) & MSI (msiexec /x /qn /norestart)'
        Write-Host '  Stage 3 (if remaining): Official ODT setup.exe /configure uninstall.xml (<Remove All="TRUE" />)'
        $c = Get-FullRemovalCommand
        Write-Host ('  Stage 4 (if remaining): {0} {1}' -f $c.FilePath, $c.Arguments)
        Write-Host ('  Fallback: Start-Process "{0}"' -f $GetHelpFallbackUri)
        return
    }

    # Stage 1: Store Appx
    Remove-StoreOfficePackages -Elevated $Elevated

    # Stage 2: Native C2R / MSI primary engine (zero download)
    Stop-OfficeProcesses
    $c2rExe = Get-ClickToRunExePath
    $inv2 = Resolve-OfficeInventory -Snapshot (Get-OfficeSnapshot -Elevated $Elevated)
    foreach ($item in $inv2.Items) {
        if ($item.Type -eq 'C2R' -and $c2rExe) {
            [void](Invoke-ExternalCommand -Command (Get-C2RRemovalCommand -Item $item -ClickToRunPath $c2rExe))
        } elseif ($item.Type -eq 'MSI') {
            $mCmd = Get-MsiRemovalCommand -Item $item
            $mCmd.Arguments = $mCmd.Arguments -replace '/qb-', '/qn'
            [void](Invoke-ExternalCommand -Command $mCmd)
        }
    }
    $rem2 = @(Resolve-OfficeInventory -Snapshot (Get-OfficeSnapshot -Elevated $Elevated)).Items | Where-Object { $_.Type -in @('C2R', 'MSI') }
    if (@($rem2).Count -eq 0) {
        Write-Host (Get-Msg 'BgWaitDone')
        $ans = Read-Host (Get-Msg 'RebootPrompt')
        if ($ans -match '^[Yy]') { Restart-Computer }
        return
    }

    # Stage 3: Official ODT secondary insurance
    Write-Host (Get-Msg 'OdtFallback' @(@($rem2).Count))
    try {
        [void](Invoke-OdtFullRemoval)
    } catch {
        Write-Warning $_.Exception.Message
    }
    $rem3 = @(Resolve-OfficeInventory -Snapshot (Get-OfficeSnapshot -Elevated $Elevated)).Items | Where-Object { $_.Type -in @('C2R', 'MSI') }
    if (@($rem3).Count -eq 0) {
        Write-Host (Get-Msg 'BgWaitDone')
        $ans = Read-Host (Get-Msg 'RebootPrompt')
        if ($ans -match '^[Yy]') { Restart-Computer }
        return
    }

    # Stage 4: GetHelpCmd final fallback
    $tmp = Join-Path $env:TEMP ('GetHelpCmd_OfficeScrub_' + [System.IO.Path]::GetRandomFileName().Replace('.', ''))
    $oldPref = $ProgressPreference
    $failure = $null
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        New-Item -ItemType Directory -Path $tmp -Force | Out-Null
        $zip = Join-Path $tmp 'GetHelpCmd.zip'
        Write-Host (Get-Msg 'Downloading')
        $ProgressPreference = 'SilentlyContinue'
        Invoke-WebRequest -Uri $GetHelpZipUrl -OutFile $zip -UseBasicParsing -ErrorAction Stop
        $ProgressPreference = $oldPref
        Expand-Archive -LiteralPath $zip -DestinationPath (Join-Path $tmp 'x') -Force
        $exe = Get-ChildItem -LiteralPath (Join-Path $tmp 'x') -Recurse -Filter 'GetHelpCmd.exe' -ErrorAction Stop | Select-Object -First 1
        if (-not $exe) { throw 'GetHelpCmd.exe not found in archive' }
        if (-not (Test-GetHelpSignature -Path $exe.FullName)) { throw (Get-Msg 'SigBad') }
        Write-Host (Get-Msg 'ExpiryNote')
        $ghCmd = Get-FullRemovalCommand -ExePath $exe.FullName
        Write-Host (Get-Msg 'Running' @(('{0} {1}' -f $ghCmd.FilePath, $ghCmd.Arguments)))
        $ghOut = Join-Path $tmp 'gethelp-stdout.txt'
        $ghErr = Join-Path $tmp 'gethelp-stderr.txt'
        $proc = Start-Process -FilePath $ghCmd.FilePath -ArgumentList $ghCmd.Arguments -WorkingDirectory $exe.DirectoryName -RedirectStandardOutput $ghOut -RedirectStandardError $ghErr -Wait -PassThru -NoNewWindow
        $code = $proc.ExitCode
        Write-Host (Get-Msg 'ExitCode' @($code))
        $outText = if (Test-Path -LiteralPath $ghOut) { Get-Content -LiteralPath $ghOut -Raw -ErrorAction SilentlyContinue } else { '' }
        $errText = if (Test-Path -LiteralPath $ghErr) { Get-Content -LiteralPath $ghErr -Raw -ErrorAction SilentlyContinue } else { '' }
        if ($outText) { Write-Host $outText.TrimEnd() }
        if ($errText) { Write-Warning $errText.TrimEnd() }
        if ($outText -match 'Error:\s*Invalid command line arguments') { throw 'GetHelpCmd: Error: Invalid command line arguments' }
        if ($code -eq 6) {
            Write-Warning (Get-Msg 'OfficeRunning06')
            return
        }
        if ($code -ne 0) { throw ('exit code {0}' -f $code) }
        Write-Host (Get-Msg 'GetHelpStarted')
    } catch {
        $failure = $_.Exception.Message
    } finally {
        $ProgressPreference = $oldPref
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
    }
    if ($failure) {
        Write-Warning (Get-Msg 'ScrubFailed' @($failure))
        Write-Warning (Get-Msg 'GetHelp2024Note')
        try { Start-Process $GetHelpFallbackUri } catch { Write-Warning $_.Exception.Message }
    }
    $ans = Read-Host (Get-Msg 'RebootPrompt')
    if ($ans -match '^[Yy]') { Restart-Computer }
}

# ---------------------------------------------------------------- elevation / UI
function Invoke-SelfElevate {
    Write-Host (Get-Msg 'Elevating')
    $extra = ''
    if ($Lang -ne 'Auto') { $extra += " -Lang $Lang" }
    if ($DryRun) { $extra += ' -DryRun' }
    try {
        if ($PSCommandPath -and (Test-Path -LiteralPath $PSCommandPath)) {
            $argList = "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`"$extra"
        } elseif ($extra) {
            $argList = "-NoProfile -ExecutionPolicy Bypass -Command `"[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; & ([scriptblock]::Create((irm '$ScriptUrl')))$extra`""
        } else {
            $argList = "-NoProfile -ExecutionPolicy Bypass -Command `"[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; irm '$ScriptUrl' | iex`""
        }
        Start-Process powershell.exe -ArgumentList $argList -Verb RunAs -ErrorAction Stop
        return $true
    } catch {
        Write-Warning (Get-Msg 'ElevateFailed')
        return $false
    }
}

function Show-Inventory {
    param($Result, [bool]$Elevated)
    $os = try { (Get-CimInstance Win32_OperatingSystem -ErrorAction Stop).Caption } catch { [Environment]::OSVersion.VersionString }
    Write-Host ''
    Write-Host (Get-Msg 'Banner') -ForegroundColor Cyan
    Write-Host (Get-Msg 'OsLine' @($os, (Get-OsArchitectureName), [System.Globalization.CultureInfo]::CurrentUICulture.Name))
    if (-not $Elevated) { Write-Host (Get-Msg 'PartialNote') -ForegroundColor Yellow }
    if ($Result.Warnings.Count -gt 0) {
        Write-Host (Get-Msg 'Warnings') -ForegroundColor Yellow
        $Result.Warnings | ForEach-Object { Write-Host ('  - ' + $_) -ForegroundColor Yellow }
    }
    if ($Result.Items.Count -eq 0) { Write-Host (Get-Msg 'NoItems'); return }
    $Result.Items | ForEach-Object {
        Write-Host ('  {0,3}  {1,-12} {2}  [{3}]  {4}' -f $_.Index, $_.Type, $_.DisplayName, $_.Version, $_.Arch)
    }
}

function Confirm-Yes {
    param([string]$Text)
    return ((Read-Host $Text) -match '^[Yy]$')
}

function Invoke-Main {
    try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }
    $script:Lang2 = Resolve-UiLanguage -Requested $Lang
    $script:Msg = Get-MessageTable -Language $script:Lang2
    try { $Host.UI.RawUI.WindowTitle = Get-Msg 'WindowTitle' } catch { }
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

    $elevated = Test-IsAdministrator
    if (-not $ScanOnly -and -not $elevated) {
        if (Invoke-SelfElevate) { return 0 } else { return 1 }
    }

    while ($true) {
        $result = Resolve-OfficeInventory -Snapshot (Get-OfficeSnapshot -Elevated $elevated)
        Show-Inventory -Result $result -Elevated $elevated
        if ($ScanOnly) { Write-Host (Get-Msg 'ScanOnlyDone'); return 0 }
        Write-Host ''
        if ($result.Items.Count -gt 0) { Write-Host (Get-Msg 'MenuSingle' @($result.Items.Count)) }
        Write-Host (Get-Msg 'MenuAll'); Write-Host (Get-Msg 'MenuRescan'); Write-Host (Get-Msg 'MenuQuit')
        $choice = (Read-Host (Get-Msg 'Prompt')).Trim()
        if ($choice -match '^[Qq]$') { Write-Host (Get-Msg 'Goodbye'); return 0 }
        if ($choice -match '^[Rr]$') { continue }
        if ($choice -match '^[Aa]$') {
            if (Confirm-Yes (Get-Msg 'ConfirmAll')) { Invoke-FullRemoval -Elevated $elevated -IsDryRun ([bool]$DryRun) }
            else { Write-Host (Get-Msg 'Cancelled') }
            continue
        }
        $n = 0
        if ([int]::TryParse($choice, [ref]$n) -and $n -ge 1 -and $n -le $result.Items.Count) {
            $item = $result.Items[$n - 1]
            if (Confirm-Yes (Get-Msg 'ConfirmSingle' @($item.DisplayName, $item.Type, $item.Version, $item.Arch))) {
                Invoke-SingleRemoval -Item $item -Elevated $elevated -IsDryRun ([bool]$DryRun)
            } else { Write-Host (Get-Msg 'Cancelled') }
            continue
        }
        Write-Warning (Get-Msg 'InvalidChoice')
    }
}

if (-not $NoRun) {
    $exitCode = Invoke-Main
    exit ([int]$exitCode)
}
