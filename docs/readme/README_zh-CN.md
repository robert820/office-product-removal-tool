<div align="center">

<a href="https://blog.dei3c.com/" target="_blank" rel="noopener noreferrer">
  <img src="https://github.com/user-attachments/assets/2830eb70-512c-4ddb-87ec-5213a6e465b1" alt="得翼科技 | Microsoft Office 产品移除工具" width="300" />
</a>

<h1>Microsoft Office 产品移除工具</h1>

<p>安全盘点与一键移除 Microsoft 365、Office 2024／2021／2019／2016、Project 与 Visio 的 PowerShell 交互式工具</p>

<p>
  <a href="../../README.md">繁體中文</a> ·
  <strong>简体中文</strong> ·
  <a href="README_en.md">English</a>
</p>

<p>
  <a href="https://github.com/robert820/office-product-removal-tool/releases/latest"><img src="https://img.shields.io/github/v/release/robert820/office-product-removal-tool?style=flat-square&label=Release" alt="Release" /></a>
  <img src="https://img.shields.io/badge/Platform-Windows%2010%2B-0078D4?style=flat-square" alt="Platform" />
  <a href="../../LICENSE"><img src="https://img.shields.io/badge/License-Freeware-4C1?style=flat-square" alt="License" /></a>
</p>

</div>

> [!NOTE]
> 本软件为免费专有软件（Freeware），授权条款请见 [LICENSE](../../LICENSE)。仅调用 Microsoft 官方移除接口与数字签名验证后的 `GetHelpCmd.exe`，绝不修改未授权的系统文件。

## 主要功能

- **支持移除 Office 2024**：补齐微软桌面版“获取帮助”（Get Help）目前尚未支持移除 Office 2024 的缺口，直接通过 Microsoft 官方 `GetHelpCmd.exe` 完成深度清理。
- **单一产品静默移除／四阶段“全部移除”双保险**：
  - 单一产品移除：直接调用原生 `OfficeClickToRun.exe`（`version.16=16.0 DisplayLevel=False forceappshutdown=True`）或 `msiexec.exe`，精准移除指定产品（例如仅移除 Visio 而保留 Office 2024）。
  - `[A]` 全部移除四阶段双保险：**Stage 1** Store Appx 移除 → **Stage 2** 原生 C2R／MSI 逐项移除（零下载，归零即结束）→ **Stage 3** 微软官方数字签名 ODT `<Remove All="TRUE" /><RemoveMSI />` 备援 → **Stage 4** `GetHelpCmd.exe` 残留收尾。
- **100% 纯 7-bit ASCII 纯文本 PowerShell 脚本**：全文件无任何非 ASCII 字符，免除编码／BOM 乱码问题，可直接检视源代码。
- **自动关闭 Office 避免退出码 06**：移除前自动关闭 Word、Excel、PowerPoint、Outlook、OneNote（含 `ONENOTEM`、`MSOSYNC`）等后台进程，大幅降低遇到微软退出码 `06` 的概率。
- **实时下载官方最新版，避开 90 天有效期**：每次执行 `[A]` 完整移除时实时从 Microsoft 官方下载地址获取最新版 `GetHelpCmd.exe` 并验证数字签名，免去手动更新与 90 天过期困扰。
- **安全与透明**：支持 `-ScanOnly`（只读盘点）与 `-DryRun`（预览命令不执行），所有移除操作均需明确确认且绝不自动重启。

## 下载与验证

在管理员 PowerShell 中执行以下一行命令即可启动：

```powershell
irm https://raw.githubusercontent.com/robert820/office-product-removal-tool/main/OfficeRemovalTool.ps1 | iex
```

或手动下载文件后执行：

| 文件名 | 适用架构 | 说明 |
| --- | --- | --- |
| [`OfficeRemovalTool.ps1`](https://github.com/robert820/office-product-removal-tool/releases/latest/download/OfficeRemovalTool.ps1) | Windows 10 / 11 (x64 / x86) | PowerShell 交互式移除脚本（100% 纯 7-bit ASCII） |

<details>
<summary>文件哈希验证（SHA-256）与 certutil 命令</summary>

- `OfficeRemovalTool.ps1` SHA-256：`f2b4f1afdc192854157e2e7c3775f08924876425eec2b7e65777db9b69a3bf95`

```powershell
certutil -hashfile OfficeRemovalTool.ps1 SHA256
```

</details>

## 快速上手

1. 以**管理员身份**打开 Windows PowerShell（5.1+）。
2. 粘贴执行：`irm https://raw.githubusercontent.com/robert820/office-product-removal-tool/main/OfficeRemovalTool.ps1 | iex`（若尚未提权，脚本会自动通过标准 UAC 请求管理员权限）。
3. 查看扫描出的 Office 产品列表，输入编号 `[1-N]` 移除单一产品，或输入 `[A]` 进行完整深度移除。
4. 若只想先盘点不移除，可先下载脚本后执行 `.\OfficeRemovalTool.ps1 -ScanOnly` 或 `.\OfficeRemovalTool.ps1 -DryRun`。

| 操作系统 | 支持状态 | 说明 |
| --- | --- | --- |
| Windows 11 (64-bit) | 已验证（L2 归零） | 已于 Windows 11 VM 实测安装并完整移除 Office 2024（`ProPlus2024Volume`）与 Visio 2024（`VisioPro2024Volume`）至 0 项残留 |
| Windows 10 (64-bit / 32-bit) | 已验证 | PowerShell 5.1+，支持 `-ScanOnly` 与 `-DryRun` 盘点验证 |

## 常见问题（FAQ）

<details>
<summary>卸载遇到错误代码 30015-25，或安装残留错误 0-1011、30088-1015、30183-1011 怎么办？</summary>

这些代码通常代表旧版 Office 的 Click-to-Run 服务、注册表或缓存文件未清理干净。请运行本工具并选择 `[A]` 完整深度移除，通过 Microsoft 官方 `GetHelpCmd.exe`（`OfficeScrubScenario`）彻底清除残留后再重启电脑即可。

</details>

<details>
<summary>执行 [A] 完整移除时出现“代码 06”怎么办？</summary>

代码 `06` 代表仍有 Office 相关程序或后台进程（例如 `WINWORD`、`EXCEL`、`ONENOTEM`、`MSOSYNC`）正在运行。请先保存工作并手动关闭所有 Office 窗口与托盘图标后，再重新运行一次即可。

</details>

<details>
<summary>为什么不直接使用 Windows 内置的“获取帮助”（Get Help）？90 天有效期是什么？</summary>

Microsoft 官方的 `GetHelpCmd.exe` 每版约有 90 天使用有效期，过期后将无法运行；本工具每次运行都会实时从微软官方下载地址获取最新版并验证数字签名，完全避开过期问题。此外，微软桌面版“获取帮助”目前尚未支持移除 Office 2024，本工具可完整补齐此缺口。

</details>

## 技术支持与授权

- 技术文章与操作教程：[得翼科技 DEI 3C Blog](https://blog.dei3c.com/)
- 问题反馈与建议：[GitHub Issues](https://github.com/robert820/office-product-removal-tool/issues)
- 授权条款：本软件为免费专有软件（Freeware），详见 [LICENSE](../../LICENSE) 与 [THIRD_PARTY_NOTICES.md](../../THIRD_PARTY_NOTICES.md)。
