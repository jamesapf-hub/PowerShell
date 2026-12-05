# Remove/Disable Unified Write Filter (UWF)


## Overview

This script disables and configures the Windows Unified Write Filter (UWF) configuration, ensuring permanent changes persist across system restarts.


> [!NOTE]
> **Log File Location:** `C:\Logs\Remove-UnifiedWriteFilter\UWFdisable.txt` (or `$env:SystemDrive\Logs\Remove-UnifiedWriteFilter\UWFdisable.txt`)

## Prerequisites

**OS Support:** Windows 10 IoT LTSC / Windows Embedded
**PowerShell:** Windows PowerShell 5.1 or PowerShell Core 7+
**Permissions:** Local Administrator rights required.


## Walkthrough & Usage Guide

1. Run the script from an Elevated PowerShell console:
   ```powershell
   .\Remove-UnifiedWriteFilter.ps1
   ```

## Fast Execute
> [!TIP]
> **Short Branded URL (phnx.it):**
> ```powershell
> irm https://phnx.it/KSKUWF1 | iex
> ```
>
> **Full Transparent GitHub Command (Run as Administrator):**
> You can download and execute this script instantly without saving the file locally:
> ```powershell
> iex (irm "https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Kiosk/Remove-UnifiedWriteFilter/Remove-UnifiedWriteFilter.ps1")
> ```
