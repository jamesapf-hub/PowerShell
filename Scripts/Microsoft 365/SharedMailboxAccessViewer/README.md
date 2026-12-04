# Microsoft 365 Shared Mailbox Access Viewer Guide

## Overview

The **Microsoft 365 Shared Mailbox Access Viewer** is a read-only desktop WPF GUI auditing tool for IT administrators and Managed Service Providers (MSPs). It inspects Exchange Online Shared Mailbox (and optional delegated User Mailbox) permissions across single users, custom user selections, all disabled user accounts, or the entire tenant.

Because Microsoft Graph API does not expose Exchange Online mailbox delegation permissions (`FullAccess`, `SendAs`, and `SendOnBehalf`), this utility connects directly to **Exchange Online PowerShell (`Connect-ExchangeOnline`)** with a single interactive sign-in, detects `AccountDisabled` state across mailboxes and unlicensed trustees, and surfaces all three permission types in one unified split-pane view.

---

### Key Features

*   **Single Interactive Sign-In (`Connect-ExchangeOnline`):** Uses the native Windows interactive sign-in popup window (WAM / embedded modal dialog) without opening external web browser tabs, plus one-click **Reconnect / Switch** support for multi-tenant MSP workflows.
*   **Complete Permission Coverage:** Checks all three Exchange Online delegation types:
    *   **Full Access** (`Get-EXOMailboxPermission`)
    *   **Send As** (`Get-EXORecipientPermission`)
    *   **Send on Behalf** (`GrantSendOnBehalfTo`)
*   **Four Audit Workflows:**
    *   **Single-User Check:** Select any user from the searchable left-hand directory and click **Check Selected User** (or double-click the user) to inspect their permissions.
    *   **Multi-User Selection:** Tick checkboxes on individual rows (or use **Select Filtered**, **Select Disabled**, and **Clear Ticks**) to audit a targeted batch of users together.
    *   **Review All Disabled Accounts:** One-click audit of every disabled user mailbox and any unlicensed/non-mailbox disabled trustees still holding Shared Mailbox delegations.
    *   **Full Tenant Review:** Scans all Shared Mailboxes with a confirmation prompt (for >25 mailboxes), live Elapsed + ETA progress, transient throttling retry/backoff, a **Stop** button, and instant `0ms` user switching afterwards.
*   **Account Status & Permission Filtering:** Filter the left directory by `All User Mailboxes`, `Disabled User Accounts Only`, `Enabled User Accounts Only`, or `All Mailboxes`, and filter results by search text, `Permission`, `Account` (`Disabled Only`, `Enabled Only`, `Non-Mailbox / Groups`), and **Include Delegated User Mailboxes**.
*   **CSV Reporting:** Export the currently visible/filtered view (`Export Current View CSV`) or the complete tenant delegation matrix (`Export Full Tenant CSV`) to CSV.

---

## Prerequisites

*   **Operating System:** Windows 10 (Build 1909+) or Windows 11 / Windows Server 2019+
*   **PowerShell Runtime:** Windows PowerShell 5.1 (`powershell.exe`) or PowerShell 7+ (`pwsh.exe`)
*   **Permissions:** Exchange Administrator, Global Reader, or Global Administrator role in the target Microsoft 365 tenant.
*   **Dependencies:**
    *   `ExchangeOnlineManagement` PowerShell module (v3.0.0+):
        ```powershell
        Install-Module ExchangeOnlineManagement -Scope CurrentUser
        ```

---

## Walkthrough & Usage Guide

### 1. Step-by-Step Instructions

1.  **Launch the Application:**
    *   Double-click `Start-Gui.bat` in the tool folder, or run `SharedMailboxAccessViewer.ps1` from PowerShell.
2.  **Sign In to Exchange Online:**
    *   Click **Sign In to Exchange Online** in the top-right header.
    *   Complete authentication in the native Microsoft interactive sign-in popup window.
    *   Once signed in, the application retrieves all User Mailboxes (with `AccountDisabled` state) and Shared Mailboxes and populates the **1. Select Users** directory.
3.  **Choose an Audit Workflow:**
    *   **Single User:** Click a user row and click **Check Selected User** (or double-click the row).
    *   **Selection of Users:** Tick the checkboxes next to two or more users (or use **Select Filtered** / **Select Disabled**), then click **Check Selected Users (N)**.
    *   **All Disabled Accounts:** Click **Review All Disabled Accounts** below the user list to surface every delegation still held by disabled user mailboxes or disabled non-mailbox trustees.
    *   **Full Tenant Review:** Click **Full Tenant Review** in the top bar to scan every Shared Mailbox (with live Elapsed/ETA readout and **Stop** cancellation support).
4.  **Filter & Export Results:**
    *   Review the KPI summary cards (**Mailboxes** / **Delegations**, **Full Access**, **Send As**, **Send On Behalf**) and filter results by keyword, Permission type, or Account status.
    *   Click **Export Current View CSV** to save only the rows visible in the current filtered view, or **Export Full Tenant CSV** to save the entire tenant delegation matrix to the `Reports/` folder.

---

### Logging & Diagnostics

All operational events, connection steps, throttling retries, and permission queries are logged both in the **Activity Log** tab and to disk:

| Location | Description |
| :--- | :--- |
| `C:\Logs\SharedMailboxAccessViewer\SharedMailboxAccessViewer_dd-MM-yy.log` | UK-timestamped (`dd/MM/yy HH:mm:ss`) diagnostic log of Exchange Online connections, mailbox queries, and CSV exports (falls back to `%LOCALAPPDATA%\Logs\SharedMailboxAccessViewer\` if `C:\Logs` is restricted). |
| `.\Reports\` | Default output directory for exported single-user, selected-users, disabled-accounts, and full-tenant CSV reports. |

---

### How Detection & Inspection Work

```mermaid
flowchart TD
    Start["Sign In to Exchange Online"] --> LoadMB["Get-EXOMailbox + AccountDisabled"]
    LoadMB --> Mode{"Audit Workflow"}
    Mode -->|"Single User"| SingleCheck["Check SendOnBehalf, SendAs & FullAccess for 1 User"]
    Mode -->|"Selected Users / Disabled Accounts / Full Review"| Confirm["Confirm Scan (>25 Mailboxes) + Stopwatch ETA"]
    Confirm --> ScanAll["Scan Shared Mailboxes (Invoke-ExoWithRetry + Resolve-ExternalTrustee)"]
    ScanAll --> Cache["Populate 0ms User Cache & Full Tenant Results"]
    Cache --> FilterView["Render Mode View (Single / Selected / Disabled / FullReview)"]
    SingleCheck --> FilterView
    FilterView --> Export["Filter & Export Current View or Full Tenant CSV"]
```

---

## Fast Execute

> [!TIP]
> **Short Branded URL (`phnx.it`):**
> ```powershell
> irm https://phnx.it/SHRDMBX | iex
> ```
> **Full Transparent GitHub Command:**
> ```powershell
> irm "https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Microsoft%20365/SharedMailboxAccessViewer/SharedMailboxAccessViewer.ps1" | iex
> ```
>
> **Run locally:**
> Double-click `Start-Gui.bat` or run:
> ```powershell
> powershell.exe -STA -ExecutionPolicy Bypass -File .\SharedMailboxAccessViewer.ps1
> ```
