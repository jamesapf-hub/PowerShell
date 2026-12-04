# Path MTU Diagnostic Tool Guide

Standalone single-file WPF PowerShell GUI utility to diagnose Path MTU mismatches, detect silent HTTPS PMTUD blackholes (such as `fast.com` stalling while smaller sites load), and safely benchmark/apply optimal adapter MTU settings.

## Overview

When an upstream router, PPPoE link, or VPN tunnel clamps the path MTU below Windows' default `1500` bytes and ICMP *Fragmentation Needed* messages are dropped along the path, standard browsing can look fine on small pages while `fast.com` or large TLS transfers hang indefinitely. **Test-Mtu** pinpoints the exact ceiling in under a second without requiring Administrator rights, proves whether large HTTPS frames are silently dropping, and optionally runs an elevated MTU sweep with automatic rollback.

### Key Features

- **Active IPv4 Adapter Baseline**: Enumerates active IPv4 NICs (`Get-NetAdapter`, `Get-NetIPInterface`, `Get-NetRoute`) with live `NlMtuBytes`, IPv4 address, link speed, default gateway, and elevation badge (with one-click **Relaunch as Admin**).
- **Exact Path MTU Discovery (No Admin Required)**: Uses `.NET` `[System.Net.NetworkInformation.Ping]` with `DontFragment = $true` to binary-search `1200..1500` byte IPv4 MTUs across `1.1.1.1`, `8.8.8.8`, `fast.com`, and custom host/IP targets, mapping results to common profiles (`1500` Ethernet, `1492` PPPoE, `1472` GRE, `1420` WireGuard, `1400` IPSec/VPN, `1280` IPv6 minimum).
- **HTTPS PMTUD Blackhole Detection**: Opens fresh non-pooled TCP/TLS requests to a small HTTPS control (`1.1.1.1`), `fast.com`, and a `~250 KB` bulk HTTPS payload with strict timeouts to distinguish **ICMP Blocked**, **Path MTU Mismatch**, and **HTTPS Large-Frame Blackhole**.
- **Step-Test & Prove Best MTU (Admin Only, Safe Auto-Revert)**: Sweeps candidate MTUs via `Set-NetIPInterface`, flushes the Windows IPv4 destination cache, records ICMP DF, `fast.com`, `250 KB` download, latency (`ms`), and speed (`Mbps`), and automatically restores the original MTU on finish, cancel, error, or window close unless explicitly applied.
- **Responsive Async UI & Reporting**: Runs probes on a background runspace with `DispatcherTimer` marshalling, logs UK-timestamped (`dd/MM/yy HH:mm:ss`) output to `C:\Logs\Test-Mtu\` (or `%LOCALAPPDATA%\Logs\Test-Mtu\`), and includes **Copy Summary** and **Open Log Folder**.

## Prerequisites

- **Operating System**: Windows 10 or Windows 11.
- **PowerShell**: Windows PowerShell 5.1 or PowerShell 7+ (Windows Desktop / WPF).
- **Permissions**:
  - **Standard User**: Full adapter inspection, ICMP DF Path MTU discovery, and HTTPS blackhole detection.
  - **Administrator**: Required only for the **Step-Test & Prove Best MTU** sweep and **Apply Recommended MTU** controls.

## Walkthrough & Usage Guide

### 1. Step-by-Step Instructions

1. Launch via `Start-Gui.bat`, PowerShell (`.\Test-Mtu.ps1`), or the Fast Execute one-liner below.
2. Confirm your active WAN or VPN interface is selected in the **IPv4 Adapter** dropdown.
3. On the **Diagnostics** tab, keep the default targets (`1.1.1.1`, `8.8.8.8`, `fast.com`) or add a custom host/IP, then click **Run Path MTU & Blackhole Check**.
4. Review the **Verdict Banner**, **Path MTU Discovery** table, and **HTTPS PMTUD Blackhole Check** table.
5. *(Optional)* If a mismatch or blackhole is detected, click **Relaunch as Admin**, open the **Step-Test & Prove Best MTU (Admin)** tab, and click **Run MTU Sweep** to benchmark candidate MTUs safely with automatic revert.
6. Click **Copy Summary** for a ticket-ready diagnostic report or **Open Log Folder** to inspect the full log.

### Logging & Diagnostics

- **Primary Log Path**: `C:\Logs\Test-Mtu\Test-Mtu_YYYY-MM-DD.log`
- **Standard-User Fallback**: `%LOCALAPPDATA%\Logs\Test-Mtu\Test-Mtu_YYYY-MM-DD.log`
- **Crash-Recovery Breadcrumb**: `%LOCALAPPDATA%\Test-Mtu\pending-revert.json` (written only while an elevated sweep is actively mutating the NIC MTU and cleared immediately upon revert or explicit apply).

## Fast Execute

> [!TIP]
> **Short Branded URL (phnx.it):**
> ```powershell
> irm https://phnx.it/TESTMTU | iex
> ```
> **Full Transparent GitHub Command:**
> ```powershell
> irm "https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Networking/Test-Mtu/Test-Mtu.ps1" | iex
> ```
