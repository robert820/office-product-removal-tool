<div align="center">

<a href="https://blog.dei3c.com/" target="_blank" rel="noopener noreferrer">
  <img src="https://github.com/user-attachments/assets/2830eb70-512c-4ddb-87ec-5213a6e465b1" alt="得翼科技 | Microsoft Office 產品移除工具" width="300" />
</a>

<h1>Microsoft Office 產品移除工具</h1>

<p>安全盤點與一鍵移除 Microsoft 365、Office 2024／2021／2019／2016、Project 與 Visio 的 PowerShell 互動式工具</p>

<p>
  <strong>繁體中文</strong> ·
  <a href="docs/readme/README_zh-CN.md">简体中文</a> ·
  <a href="docs/readme/README_en.md">English</a>
</p>

<p>
  <a href="https://github.com/robert820/office-product-removal-tool/releases/latest"><img src="https://img.shields.io/github/v/release/robert820/office-product-removal-tool?style=flat-square&label=Release" alt="Release" /></a>
  <img src="https://img.shields.io/badge/Platform-Windows%2010%2B-0078D4?style=flat-square" alt="Platform" />
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-Freeware-4C1?style=flat-square" alt="License" /></a>
</p>

</div>

> [!NOTE]
> 本軟體為免費專有軟體（Freeware），授權條款請見 [LICENSE](LICENSE)。僅呼叫 Microsoft 官方移除介面與數位簽章驗證後的 `GetHelpCmd.exe`，絕不修改未授權的系統檔案。

## 主要功能

- **支援移除 Office 2024**：補齊微軟視窗版「取得協助」（Get Help）目前尚未支援移除 Office 2024 的缺口，直接透過 Microsoft 官方 `GetHelpCmd.exe` 完成深度清理。
- **單一產品靜默移除／四階段「全部移除」雙保險**：
  - 單一產品移除：直接呼叫原生 `OfficeClickToRun.exe`（`version.16=16.0 DisplayLevel=False forceappshutdown=True`）或 `msiexec.exe`，精準移除指定產品（例如僅移除 Visio 而保留 Office 2024）。
  - `[A]` 全部移除四階段雙保險：**Stage 1** Store Appx 移除 → **Stage 2** 原生 C2R／MSI 逐項移除（零下載，歸零即結束）→ **Stage 3** 微軟官方數位簽章 ODT `<Remove All="TRUE" /><RemoveMSI />` 備援 → **Stage 4** `GetHelpCmd.exe` 殘留收尾。
- **100% 純 7-bit ASCII 純文字 PowerShell 腳本**：全檔無任何非 ASCII 字元，免除編碼／BOM 亂碼問題，可直接檢視原始碼。
- **自動關閉 Office 避免退出碼 06**：移除前自動關閉 Word、Excel、PowerPoint、Outlook、OneNote（含 `ONENOTEM`、`MSOSYNC`）等背景程序，大幅降低撞到微軟退出碼 `06` 的機率。
- **即時下載官方最新版，避開 90 天效期**：每次執行 `[A]` 完整移除時即時從 Microsoft 官方載點下載最新版 `GetHelpCmd.exe` 並驗證數位簽章，免去手動更新與 90 天過期困擾。
- **安全與透明**：支援 `-ScanOnly`（唯讀盤點）與 `-DryRun`（預覽指令不執行），所有移除動作皆需明確確認且絕不自動重新開機。

## 下載與驗證

在系統管理員 PowerShell 中執行以下一行指令即可啟動：

```powershell
irm https://raw.githubusercontent.com/robert820/office-product-removal-tool/main/OfficeRemovalTool.ps1 | iex
```

或手動下載檔案後執行：

| 檔案名稱 | 適用架構 | 說明 |
| --- | --- | --- |
| [`OfficeRemovalTool.ps1`](https://github.com/robert820/office-product-removal-tool/releases/latest/download/OfficeRemovalTool.ps1) | Windows 10 / 11 (x64 / x86) | PowerShell 互動式移除腳本（100% 純 7-bit ASCII） |

<details>
<summary>檔案雜湊驗證（SHA-256）與 certutil 指令</summary>

- `OfficeRemovalTool.ps1` SHA-256：`f2b4f1afdc192854157e2e7c3775f08924876425eec2b7e65777db9b69a3bf95`

```powershell
certutil -hashfile OfficeRemovalTool.ps1 SHA256
```

</details>

## 快速上手

1. 以**系統管理員身分**開啟 Windows PowerShell（5.1+）。
2. 貼上執行：`irm https://raw.githubusercontent.com/robert820/office-product-removal-tool/main/OfficeRemovalTool.ps1 | iex`（若尚未提權，腳本會自動透過標準 UAC 請求管理員權限）。
3. 檢視掃描出的 Office 產品清單，輸入編號 `[1-N]` 移除單一產品，或輸入 `[A]` 進行完整深度移除。
4. 若只想先盤點不移除，可先下載腳本後執行 `.\OfficeRemovalTool.ps1 -ScanOnly` 或 `.\OfficeRemovalTool.ps1 -DryRun`。

| 作業系統 | 支援狀態 | 說明 |
| --- | --- | --- |
| Windows 11 (64-bit) | 已驗證（L2 歸零） | 已於 Windows 11 VM 實測安裝並完整移除 Office 2024（`ProPlus2024Volume`）與 Visio 2024（`VisioPro2024Volume`）至 0 項殘留 |
| Windows 10 (64-bit / 32-bit) | 已驗證 | PowerShell 5.1+，支援 `-ScanOnly` 與 `-DryRun` 盤點驗證 |

## 常見問題（FAQ）

<details>
<summary>解除安裝遇到錯誤代碼 30015-25，或安裝殘留錯誤 0-1011、30088-1015、30183-1011 怎麼辦？</summary>

這些代碼通常代表舊版 Office 的 Click-to-Run 服務、登錄檔或暫存檔案未清理乾淨。請執行本工具並選擇 `[A]` 完整深度移除，透過 Microsoft 官方 `GetHelpCmd.exe`（`OfficeScrubScenario`）徹底清除殘留後再重新啟動電腦即可。

</details>

<details>
<summary>執行 [A] 完整移除時出現「代碼 06」怎麼辦？</summary>

代碼 `06` 代表仍有 Office 相關程式或背景程序（例如 `WINWORD`、`EXCEL`、`ONENOTEM`、`MSOSYNC`）正在執行中。請先儲存工作並手動關閉所有 Office 視窗與系統匣圖示後，再重新執行一次即可。

</details>

<details>
<summary>為什麼不直接用 Windows 內建的「取得協助」（Get Help）？90 天效期是什麼？</summary>

Microsoft 官方的 `GetHelpCmd.exe` 每版約有 90 天使用效期，過期後會無法執行；本工具每次執行都會即時從微軟官方載點下載最新版並驗證數位簽章，完全避開過期問題。此外，微軟視窗版「取得協助」目前尚未支援移除 Office 2024，本工具可完整補齊此缺口。

</details>

## 技術支援與授權

- 技術文章與操作教學：[得翼科技 DEI 3C Blog](https://blog.dei3c.com/)
- 問題回報與建議：[GitHub Issues](https://github.com/robert820/office-product-removal-tool/issues)
- 授權條款：本軟體為免費專有軟體（Freeware），詳見 [LICENSE](LICENSE) 與 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。
