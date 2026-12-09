#requires -Version 5.1
# Offline, read-only fixture tests for OfficeRemovalTool.ps1 (pure functions only; never uninstalls anything).
$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'OfficeRemovalTool.ps1'
$script:fail = 0; $script:pass = 0
function Assert-That([string]$Name, [bool]$Cond) {
    if ($Cond) { $script:pass++; Write-Host "PASS  $Name" } else { $script:fail++; Write-Host "FAIL  $Name" -ForegroundColor Red }
}

# 1. Pure 7-bit ASCII + AST
$bytes = [System.IO.File]::ReadAllBytes($scriptPath)
Assert-That 'Pure 7-bit ASCII (all bytes <= 0x7F)' (@($bytes | Where-Object { $_ -gt 0x7F }).Count -eq 0)
$tokens = $null; $errs = $null
[void][System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$errs)
Assert-That 'AST parse errors = 0' ($errs.Count -eq 0)
if ($errs.Count) { $errs | ForEach-Object { Write-Host $_.Message } }

# Load functions only
. $scriptPath -NoRun

# 2. C2R split
$snap = @{ C2R = @(@{ ProductReleaseIds = 'O365ProPlusRetail,VisioPro2021Volume,ProjectPro2021Volume'; VersionToReport = '16.0.17928.20156'; Platform = 'x64'; ClientCulture = 'zh-tw' })
    Arp = @(); Appx = @(); Warnings = @() }
$r = Resolve-OfficeInventory -Snapshot $snap
Assert-That 'C2R splits into 3 items' ($r.Items.Count -eq 3 -and @($r.Items | Where-Object Type -eq 'C2R').Count -eq 3)
Assert-That 'C2R carries version/arch/culture' ($r.Items[0].Version -eq '16.0.17928.20156' -and $r.Items[0].Arch -eq 'x64' -and $r.Items[0].Culture -eq 'zh-tw')
Assert-That 'Index is 1..N' (($r.Items.Index -join ',') -eq '1,2,3')

# 3. MSI strict filter
$g = '{90160000-0011-0000-0000-0000000FF1CE}'
$arp = @(
    @{ PSChildName = $g; DisplayName = 'Microsoft Office Professional Plus 2016'; Publisher = 'Microsoft Corporation'; WindowsInstaller = 1; DisplayVersion = '16.0.4266.1001'; Arch = 'x86'; Source = 'HKLM' },
    @{ PSChildName = '{90160000-0011-0000-0000-0000000FF1CF}'; DisplayName = 'Microsoft Office NonMsi'; Publisher = 'Microsoft Corporation'; DisplayVersion = '1' },
    @{ PSChildName = '{11111111-2222-3333-4444-555555555555}'; DisplayName = 'Acme Office Project'; Publisher = 'Acme'; WindowsInstaller = 1 },
    @{ PSChildName = '{11111111-2222-3333-4444-555555555556}'; DisplayName = 'Microsoft Office Licensing'; Publisher = 'Microsoft Corporation'; WindowsInstaller = 1 },
    @{ PSChildName = '{11111111-2222-3333-4444-555555555557}'; DisplayName = 'Microsoft Teams Meeting Add-in for Microsoft Office'; Publisher = 'Microsoft Corporation'; WindowsInstaller = 1 },
    @{ PSChildName = 'NotAGuid'; DisplayName = 'Microsoft Office Bad'; Publisher = 'Microsoft Corporation'; WindowsInstaller = 1 }
)
$r = Resolve-OfficeInventory -Snapshot @{ C2R = @(); Arp = $arp; Appx = @(); Warnings = @() }
Assert-That 'Only the valid MSI product remains' ($r.Items.Count -eq 1 -and $r.Items[0].TargetId -eq $g -and $r.Items[0].Type -eq 'MSI')

# 4. WOW64 dedup + C2R ARP entry
$c = @{ ProductReleaseIds = 'O365ProPlusRetail'; VersionToReport = '16.0.1'; Platform = 'x64'; ClientCulture = 'en-us' }
$arpC2r = @{ PSChildName = 'O365ProPlusRetail - en-us'; DisplayName = 'Microsoft 365 Apps for enterprise'; Publisher = 'Microsoft Corporation' }
$r = Resolve-OfficeInventory -Snapshot @{ C2R = @($c, $c); Arp = @($arpC2r); Appx = @(); Warnings = @() }
Assert-That 'C2R 64/32 + ARP deduplicated to 1' ($r.Items.Count -eq 1)
$arp2 = @($arp[0], $arp[0])
$r = Resolve-OfficeInventory -Snapshot @{ C2R = @(); Arp = $arp2; Appx = @(); Warnings = @() }
Assert-That 'Identical MSI rows deduplicated' ($r.Items.Count -eq 1)

# 5. Empty + warning
$r = Resolve-OfficeInventory -Snapshot @{ C2R = @(); Arp = @(); Appx = @(); Warnings = @('UnauthorizedAccessException: HKLM\...') }
Assert-That 'Empty inventory keeps warning, no crash' ($r.Items.Count -eq 0 -and $r.Warnings.Count -eq 1)

# Appx item
$r = Resolve-OfficeInventory -Snapshot @{ C2R = @(); Arp = @(); Warnings = @()
    Appx = @(@{ Name = 'Microsoft.Office.Desktop'; PackageFullName = 'Microsoft.Office.Desktop_16.0_x64__8wekyb3d8bbwe'; Version = '16.0'; Architecture = 'X64'; Source = 'Appx(AllUsers)' }) }
Assert-That 'Appx item typed Store(Appx)' ($r.Items.Count -eq 1 -and $r.Items[0].Type -eq 'Store(Appx)' -and $r.Items[0].Arch -eq 'x64')

# 6. Localization
$zh = Get-MessageTable -Language 'zh-TW'; $en = Get-MessageTable -Language 'en-US'
$missing = @($zh.Keys | Where-Object { -not $en.ContainsKey($_) }) + @($en.Keys | Where-Object { -not $zh.ContainsKey($_) })
Assert-That 'Dictionaries have identical keys' ($missing.Count -eq 0)
Assert-That 'zh-TW dictionary decoded to Traditional Chinese without \u escapes' ($zh.Banner -match '[\u4e00-\u9fff]' -and -not ($zh.Values | Where-Object { $_ -match '\\u[0-9a-fA-F]{4}' }))
Assert-That 'Lang override wins over culture' ((Resolve-UiLanguage -Requested 'zh-TW' -CultureName 'en-US') -eq 'zh-TW' -and (Resolve-UiLanguage -Requested 'en-US' -CultureName 'zh-TW') -eq 'en-US')
Assert-That 'Auto: zh-TW/zh-HK -> zh-TW, de-DE -> en-US' ((Resolve-UiLanguage -CultureName 'zh-HK') -eq 'zh-TW' -and (Resolve-UiLanguage -CultureName 'de-DE') -eq 'en-US')

# 7. Command builders
$item = [pscustomobject]@{ TargetId = 'O365ProPlusRetail'; Culture = 'zh-tw'; Version = '16.0.1' }
$cmd = Get-C2RRemovalCommand -Item $item -ClickToRunPath 'C:\x\OfficeClickToRun.exe'
Assert-That 'C2R args contain productstoremove=<Id>.16_<Culture>_x-none and DisplayLevel=False' ($cmd.Arguments -like '*productstoremove=O365ProPlusRetail.16_zh-tw_x-none*' -and $cmd.Arguments -like '*version.16=16.0*' -and $cmd.Arguments -like '*DisplayLevel=False*')
$m = Get-MsiRemovalCommand -Item ([pscustomobject]@{ TargetId = $g })
Assert-That 'MSI valid GUID builds msiexec /x' ($m.FilePath -eq 'msiexec.exe' -and $m.Arguments -eq "/x $g /qb- /norestart")
$threw = $false; try { [void](Get-MsiRemovalCommand -Item ([pscustomobject]@{ TargetId = '{x} & calc' })) } catch { $threw = $true }
Assert-That 'MSI malformed GUID rejected' $threw
$f = Get-FullRemovalCommand
Assert-That 'Full removal args exact (-S OfficeScrubScenario -AcceptEula, no -OfficeVersion/-CloseOffice)' ($f.Arguments -eq '-S OfficeScrubScenario -AcceptEula' -and $f.Arguments -notlike '*OfficeVersion*' -and $f.Arguments -notlike '*CloseOffice*')

# 8. Process list, ExitCode 06 guard, and Get Help 2024 note
Assert-That 'OfficeProcessNames includes onenotem and msosync' ($OfficeProcessNames -contains 'onenotem' -and $OfficeProcessNames -contains 'msosync')
Assert-That 'Localization includes OfficeRunning06 and GetHelp2024Note' ($zh.ContainsKey('OfficeRunning06') -and $en.ContainsKey('OfficeRunning06') -and $zh.ContainsKey('GetHelp2024Note') -and $en.ContainsKey('GetHelp2024Note') -and $zh.ContainsKey('BgWaitStart') -and $zh.ContainsKey('BgWaitDone'))
$rawText = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
Assert-That 'ExitCode 6 handled separately with return before fallback' ($rawText -match 'if\s*\(\s*\$code\s*-eq\s*6\s*\)\s*\{[^}]*OfficeRunning06[^}]*return' -and $rawText -match 'GetHelp2024Note')

# 9. ODT helpers
$mockHtml = '<a href="https://download.microsoft.com/download/6c1eeb25-cf8b-41d9-8d0d-cc1dbc032140/officedeploymenttool_20527-20150.exe">Download</a>'
Assert-That 'Resolve-OdtDownloadUrl extracts download.microsoft.com URL' ((Resolve-OdtDownloadUrl -PageHtml $mockHtml) -eq 'https://download.microsoft.com/download/6c1eeb25-cf8b-41d9-8d0d-cc1dbc032140/officedeploymenttool_20527-20150.exe')
$evilHtml = '<a href="https://evil.example.com/officedeploymenttool_20527.exe">Download</a>'
Assert-That 'Resolve-OdtDownloadUrl rejects non-Microsoft domain' ($null -eq (Resolve-OdtDownloadUrl -PageHtml $evilHtml))
$odtXml = Get-OdtUninstallXmlContent
Assert-That 'Get-OdtUninstallXmlContent has Remove All, RemoveMSI, Display None, FORCEAPPSHUTDOWN' ($odtXml -match '<Remove All="TRUE" />' -and $odtXml -match '<RemoveMSI />' -and $odtXml -match 'Display Level="None"' -and $odtXml -match 'FORCEAPPSHUTDOWN')

Write-Host ("`nPassed: {0}  Failed: {1}" -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
exit 0
