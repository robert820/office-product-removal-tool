<div align="center">

<a href="https://blog.dei3c.com/" target="_blank" rel="noopener noreferrer">
  <img src="https://github.com/user-attachments/assets/2830eb70-512c-4ddb-87ec-5213a6e465b1" alt="DEI 3C | Microsoft Office Product Removal Tool" width="300" />
</a>

<h1>Microsoft Office Product Removal Tool</h1>

<p>Interactive PowerShell utility to safely inventory and remove Microsoft 365, Office 2024/2021/2019/2016, Project, and Visio</p>

<p>
  <a href="../../README.md">繁體中文</a> ·
  <a href="README_zh-CN.md">简体中文</a> ·
  <strong>English</strong>
</p>

<p>
  <a href="https://github.com/robert820/office-product-removal-tool/releases/latest"><img src="https://img.shields.io/github/v/release/robert820/office-product-removal-tool?style=flat-square&label=Release" alt="Release" /></a>
  <img src="https://img.shields.io/badge/Platform-Windows%2010%2B-0078D4?style=flat-square" alt="Platform" />
  <a href="../../LICENSE"><img src="https://img.shields.io/badge/License-Freeware-4C1?style=flat-square" alt="License" /></a>
</p>

</div>

> [!NOTE]
> This software is proprietary freeware; see [LICENSE](../../LICENSE) for terms. It only invokes official Microsoft removal interfaces and signature-verified `GetHelpCmd.exe`, and never modifies unauthorized system files.

## Key Features

- **Supports Office 2024 Removal**: Bridges the gap where the built-in Windows Get Help app does not yet support removing Office 2024, using Microsoft's official `GetHelpCmd.exe` for deep cleanup.
- **Single-Product Silent Removal / 4-Stage Full Removal**:
  - Single-product removal: directly invokes native `OfficeClickToRun.exe` (`version.16=16.0 DisplayLevel=False forceappshutdown=True`) or `msiexec.exe` (e.g., removing Visio 2024 while keeping Office 2024).
  - `[A]` Full Removal 4-stage architecture: **Stage 1** Store Appx → **Stage 2** Native C2R/MSI per-item removal (zero download, stops if 0 remaining) → **Stage 3** Microsoft signed ODT `<Remove All="TRUE" /><RemoveMSI />` fallback → **Stage 4** `GetHelpCmd.exe` final fallback.
- **100% Pure 7-bit ASCII Plain-Text PowerShell Script**: Zero non-ASCII bytes, eliminating encoding/BOM issues across all Windows locales; source code is directly inspectable.
- **Auto-Close Office Processes to Avoid Exit Code 06**: Automatically closes Word, Excel, PowerPoint, Outlook, OneNote (including `ONENOTEM` and `MSOSYNC`) before scrubbing to minimize exit code `06` failures.
- **Always Fresh Official Binary (No 90-Day Expiry)**: Downloads the latest `GetHelpCmd.exe` directly from Microsoft on demand and verifies its Authenticode signature, avoiding the 90-day build expiration.
- **Safe & Transparent**: Supports `-ScanOnly` (read-only inventory) and `-DryRun` (command preview), requires explicit confirmation, and never restarts your PC automatically.

## Download & Verification

Run the following one-liner in an Administrator PowerShell window:

```powershell
irm https://raw.githubusercontent.com/robert820/office-product-removal-tool/main/OfficeRemovalTool.ps1 | iex
```

Or download the script manually:

| File | Architecture | Description |
| --- | --- | --- |
| [`OfficeRemovalTool.ps1`](https://github.com/robert820/office-product-removal-tool/releases/latest/download/OfficeRemovalTool.ps1) | Windows 10 / 11 (x64 / x86) | Interactive PowerShell removal script (100% pure 7-bit ASCII) |

<details>
<summary>SHA-256 Checksum &amp; certutil Verification</summary>

- `OfficeRemovalTool.ps1` SHA-256: `f2b4f1afdc192854157e2e7c3775f08924876425eec2b7e65777db9b69a3bf95`

```powershell
certutil -hashfile OfficeRemovalTool.ps1 SHA256
```

</details>

## Quick Start

1. Open Windows PowerShell (5.1+) **as Administrator**.
2. Run: `irm https://raw.githubusercontent.com/robert820/office-product-removal-tool/main/OfficeRemovalTool.ps1 | iex` (if not elevated, the script requests elevation via standard UAC).
3. Review the detected Office products, enter `[1-N]` to remove a single product, or `[A]` for full deep removal.
4. For read-only inspection or command preview, download the script and run `.\OfficeRemovalTool.ps1 -ScanOnly` or `.\OfficeRemovalTool.ps1 -DryRun`.

| Operating System | Support Status | Notes |
| --- | --- | --- |
| Windows 11 (64-bit) | Verified (L2 Zero-Leftover) | Verified in Windows 11 VM: installed and cleanly removed Office 2024 (`ProPlus2024Volume`) and Visio 2024 (`VisioPro2024Volume`) to 0 remaining items |
| Windows 10 (64-bit / 32-bit) | Verified | PowerShell 5.1+, `-ScanOnly` and `-DryRun` inventory verified |

## FAQ

<details>
<summary>What if I get uninstall error 30015-25 or leftover install errors 0-1011, 30088-1015, or 30183-1011?</summary>

These error codes typically indicate leftover Click-to-Run services, registry keys, or cached files from a previous Office installation. Run this tool and choose `[A]` for full deep removal using Microsoft's official `GetHelpCmd.exe` (`OfficeScrubScenario`), then restart your PC.

</details>

<details>
<summary>What does exit code 06 mean during [A] full removal?</summary>

Exit code `06` means Office applications or background processes (such as `WINWORD`, `EXCEL`, `ONENOTEM`, or `MSOSYNC`) are still running. Save your work, manually close all Office windows and tray icons, and run the tool again.

</details>

<details>
<summary>Why not just use the Windows Get Help app? What is the 90-day expiry?</summary>

Each build of Microsoft's `GetHelpCmd.exe` expires after roughly 90 days. This tool fetches the latest signed binary directly from Microsoft every time you run `[A]`, so it never expires. Additionally, the Windows Get Help app does not currently support removing Office 2024, which this tool handles.

</details>

## Support & License

- Technical guides: [DEI 3C Blog](https://blog.dei3c.com/)
- Bug reports & feedback: [GitHub Issues](https://github.com/robert820/office-product-removal-tool/issues)
- License: Proprietary Freeware — see [LICENSE](../../LICENSE) and [THIRD_PARTY_NOTICES.md](../../THIRD_PARTY_NOTICES.md).
