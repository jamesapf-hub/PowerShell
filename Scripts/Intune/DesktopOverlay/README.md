# Intune IT Support Desktop Overlay Guide

## Overview
> **Short Description:** Self-contained visual GUI studio and automated packager to build, preview, and deploy customized desktop IT support overlays via Intune.

A self-contained Windows Forms GUI studio and automated Intune Win32 packaging tool that enables IT administrators to design, customize, preview, and package a persistent desktop IT support overlay for corporate workstations — runnable either directly via Fast Execute (`irm | iex`) or from a cloned repository folder.

The overlay displays critical helpdesk contact information (Phone, Email, Hours), system diagnostics (Computer Name, User, IP Address, Serial Number), and brand customization directly on the user's desktop, with options for position, transparency, font family, and top-level pin controls.

### Key Features
* **Self-Contained Visual Studio (`OverlayStudio.ps1`):** Real-time interactive preview for customizing overlay placement, background opacity, colors, helpdesk phone, email, hours, and system diagnostic fields.
* **Fast Execute Ready (`irm | iex`):** Embeds all four endpoint payload scripts (`Start-ITOverlay.ps1`, `Install-ITOverlay.ps1`, `Detect-ITOverlay.ps1`, `Uninstall-ITOverlay.ps1`) and the IntuneWin packager logic so no local clone is required.
* **Instant Live Desktop Preview:** Stages and launches a live preview overlay without requiring Intune enrollment or system reboots.
* **Automated Intune Win32 Packager:** Automatically locates or downloads and Authenticode-verifies `IntuneWinAppUtil.exe` (cached in `%LOCALAPPDATA%\IntuneWinAppUtil\`) and exports `Install-ITOverlay.intunewin`, `Detect-ITOverlay.ps1`, and `Intune-Deployment-Instructions.txt` to your chosen Output Folder.
* **Persistent Logon Trigger:** Registers a lightweight Windows Scheduled Task under `C:\ProgramData\ITSupportOverlay` to automatically display the overlay at user logon.

> [!NOTE]
> **Log File Location:** `C:\Logs\DesktopOverlay\` (`OverlayStudio.log`, `Install.log`, `Overlay.log`, `Detection.log`, and `Uninstall.log`)

## Prerequisites

**OS Support:** Windows 10 / Windows 11  
**PowerShell:** Windows PowerShell 5.1+  
**Permissions:** Standard user to design and package; Local Administrator rights required on endpoints for Intune installation  
**Dependencies:** Built-in Windows Forms & System.Drawing assemblies; internet access on first run if `IntuneWinAppUtil.exe` is not cached locally

## Walkthrough & Usage Guide

### 1. Step-by-Step Instructions

#### Option A: Fast Execute (`irm | iex`) or Visual Studio GUI (`OverlayStudio.ps1`)
1. Run the Fast Execute command below in PowerShell (or double-click `Launch-Studio.bat` / run `powershell.exe -ExecutionPolicy Bypass -File .\OverlayStudio.ps1` locally).
2. Customize the overlay settings in the left panel:
   - **Content & Typography:** Edit Header Title, Support Phone, Support Email, Support Hours, Font Family, and Field Order.
   - **Theme Colors & Opacity:** Pick Accent, Background, and Text colors and adjust Card Opacity (`60%–100%`).
   - **Placement, Sizing & Z-Order:** Choose Screen Corner, Widget Size, and Desktop Background vs Always On Top.
   - **Visible Diagnostic Fields:** Toggle Host Name, User Name, IPv4 Address, and Serial Number.
   - **Output Folder:** Keep the default (`.\output` locally, or `Desktop\ITSupportOverlay-Intune` via `irm | iex`) or click **Browse...** to choose another folder.
3. Click **Test Live Overlay on Desktop** to preview the live overlay widget on your screen (**Stop Overlay** to close it).
4. Click **Export and Build Intune Package** to generate `Install-ITOverlay.intunewin`, `Detect-ITOverlay.ps1`, and `Intune-Deployment-Instructions.txt`.

#### Option B: Building via Command Line (`Build-IntunePackage.ps1`)
1. Open PowerShell in the `DesktopOverlay` directory.
2. Run `.\Build-IntunePackage.ps1`.
3. The script verifies `src/` payload files, resolves or downloads `IntuneWinAppUtil.exe`, and outputs the `.intunewin` package, `Detect-ITOverlay.ps1`, and `Intune-Deployment-Instructions.txt` into `output/`.

### 2. Intune Portal Upload Parameters

When creating the Win32 App in Microsoft Intune Admin Center:
- **Install Command:** `powershell.exe -ExecutionPolicy Bypass -WindowStyle Hidden -File .\Install-ITOverlay.ps1`
- **Uninstall Command:** `powershell.exe -ExecutionPolicy Bypass -WindowStyle Hidden -File .\Uninstall-ITOverlay.ps1`
- **Install Behavior:** System
- **Detection Rules:** Use custom script `Detect-ITOverlay.ps1`

## Fast Execute

> [!TIP]
> **Short Branded URL (`phnx.it`):**
> ```powershell
> irm https://phnx.it/OVERLAY | iex
> ```
> **Full Transparent GitHub Command:**
> ```powershell
> irm "https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Intune/DesktopOverlay/OverlayStudio.ps1" | iex
> ```
> **Run Studio Locally (from a cloned folder):**
> Double-click `Launch-Studio.bat` or run:
> ```powershell
> powershell.exe -ExecutionPolicy Bypass -File .\OverlayStudio.ps1
> ```
