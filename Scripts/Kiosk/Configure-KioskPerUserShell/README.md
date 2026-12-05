# Kiosk Per-User Shell Customization

## Overview
The `Configure-KioskPerUserShell.ps1` script configures registry settings to launch a custom user shell (e.g. Wyze Easy Setup Shell) for a specific local kiosk user.

> [!NOTE]
> **Log File Location:** `C:\Logs\Configure-KioskPerUserShell\Wyse_Shell_Lock.txt` (or `$env:SystemDrive\Logs\Configure-KioskPerUserShell\Wyse_Shell_Lock.txt`)

## Prerequisites
OS Support: Windows 10 / 11 / Windows Server
PowerShell: Windows PowerShell 5.1 or PowerShell Core 7+
Permissions: Local Administrator rights required (modifies Winlogon registry keys).

## Walkthrough & Usage Guide

1. Open an Elevated PowerShell console.
2. Execute the script specifying the kiosk username and path to your shell executable:
   ```powershell
   .\Configure-KioskPerUserShell.ps1 -KioskUser "User" -ShellPath "C:\Program Files\Wyse\WyseEasySetup\WyseEasySetupShell.exe"
   ```

## Fast Execute
> [!TIP]
> **Short Branded URL (phnx.it):**
> ```powershell
> irm https://phnx.it/KSKSHL1 | iex
> ```
>
> **Full Transparent GitHub Command (Run as Administrator):**
> You can download and execute this script instantly without saving the file locally:
> ```powershell
> iex (irm "https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Kiosk/Configure-KioskPerUserShell/Configure-KioskPerUserShell.ps1")
> ```
