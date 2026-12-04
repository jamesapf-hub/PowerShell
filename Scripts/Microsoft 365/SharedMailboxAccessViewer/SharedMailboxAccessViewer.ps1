<#
.SYNOPSIS
    Microsoft 365 Shared Mailbox Access Viewer - Interactive WPF GUI Tool (v2.0)

.DESCRIPTION
    Provides a fast, read-only PowerShell WPF GUI to audit which Shared Mailboxes (and optionally delegated User Mailboxes)
    users can access across Exchange Online:
    - Full Access (Get-EXOMailboxPermission)
    - Send As (Get-EXORecipientPermission)
    - Send on Behalf (GrantSendOnBehalfTo)

    Supports four audit workflows:
    1. Single-User Lookup: Select any user from the left pane and click "Check Selected User" (or double-click).
    2. Multi-User Selection: Tick checkboxes (or use Select Filtered / Select Disabled) and run a combined batch review.
    3. Disabled Accounts Review: One-click audit of all disabled user accounts and unlicensed disabled trustees holding delegations.
    4. Full Tenant Review: Scans all Shared Mailboxes with live Elapsed/ETA progress, throttling retry, and non-mailbox trustee resolution.

.PARAMETER ExportCsvPath
    Directory path where exported CSV reports are saved. Defaults to .\Reports inside the tool folder.

.EXAMPLE
    .\SharedMailboxAccessViewer.ps1
    Launches the interactive WPF GUI application and prompts for Exchange Online sign-in when requested.

.EXAMPLE
    .\SharedMailboxAccessViewer.ps1 -ExportCsvPath "C:\Reports\SharedMailboxes"
    Launches the WPF GUI application with a custom default CSV export directory.

.NOTES
    Script Name:   SharedMailboxAccessViewer.ps1
    Author:        JP
    Version:       2.0
    Created:       28/10/26
    Last Modified: 04/12/26
    Requires:      PowerShell 5.1 or PowerShell 7+, ExchangeOnlineManagement module
    Log Path:      C:\Logs\SharedMailboxAccessViewer\
#>

[CmdletBinding()]
param (
    [Parameter(Mandatory = $false)]
    [string]$ExportCsvPath = ""
)

# -------------------------------------------------------------------------
# STA Threading Enforcement (Required for WPF GUI; supports local & irm | iex)
# -------------------------------------------------------------------------
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    $scriptPath = if ($PSScriptRoot -and $MyInvocation.MyCommand.Name) {
        Join-Path $PSScriptRoot $MyInvocation.MyCommand.Name
    } elseif ($PSCommandPath) {
        $PSCommandPath
    } else {
        $null
    }
    if (-not $scriptPath -or -not (Test-Path -Path $scriptPath -PathType Leaf)) {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
        $cacheRoot = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'SharedMailboxAccessViewer'
        if (-not (Test-Path -Path $cacheRoot)) {
            $null = New-Item -Path $cacheRoot -ItemType Directory -Force
        }
        $scriptPath = Join-Path -Path $cacheRoot -ChildPath 'SharedMailboxAccessViewer.ps1'
        Invoke-WebRequest -Uri 'https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Microsoft%20365/SharedMailboxAccessViewer/SharedMailboxAccessViewer.ps1' -OutFile $scriptPath -UseBasicParsing -ErrorAction Stop
    }
    Start-Process powershell.exe -ArgumentList "-STA -ExecutionPolicy Bypass -NoProfile -WindowStyle Hidden -File `"$scriptPath`""
    exit
}

# -------------------------------------------------------------------------
# Load Required Assemblies & Hide Console Window (Single GUI Window Only)
# -------------------------------------------------------------------------
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms, System.Drawing

# Painted Windows 11 Chrome Helper (Frame / DwmSetWindowAttribute Pattern)
if (-not ('Win11ChromeHelper' -as [type])) {
    $chromeCSharp = @'
using System;
using System.Runtime.InteropServices;

public class Win11ChromeHelper
{
    private const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20;
    private const int DWMWA_WINDOW_CORNER_PREFERENCE = 33;
    private const int DWMWA_BORDER_COLOR = 34;
    private const int DWMWA_CAPTION_COLOR = 35;
    private const int DWMWA_TEXT_COLOR = 36;
    private const int DWMWCP_ROUND = 2;

    [DllImport("dwmapi.dll", PreserveSig = true)]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

    [DllImport("dwmapi.dll", PreserveSig = true)]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref uint attrValue, int attrSize);

    public static void ApplyWindowChrome(IntPtr hwnd, bool isDark)
    {
        if (hwnd == IntPtr.Zero) return;

        try
        {
            int darkVal = isDark ? 1 : 0;
            DwmSetWindowAttribute(hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE, ref darkVal, sizeof(int));

            int cornerVal = DWMWCP_ROUND;
            DwmSetWindowAttribute(hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, ref cornerVal, sizeof(int));

            uint captionBgr = isDark ? 0x0026160Fu : 0x00FFFFFFu; // #0F1626 dark / #FFFFFF light
            uint textBgr    = isDark ? 0x00FCFAF8u : 0x002A170Fu; // #F8FAFC dark / #0F172A light
            uint borderBgr  = isDark ? 0x003B291Eu : 0x00E1D5CBu; // #1E293B dark / #CBD5E1 light

            DwmSetWindowAttribute(hwnd, DWMWA_CAPTION_COLOR, ref captionBgr, sizeof(uint));
            DwmSetWindowAttribute(hwnd, DWMWA_TEXT_COLOR, ref textBgr, sizeof(uint));
            DwmSetWindowAttribute(hwnd, DWMWA_BORDER_COLOR, ref borderBgr, sizeof(uint));
        }
        catch
        {
            // Ignore gracefully on Windows 10 hosts lacking Win11 DWM attributes
        }
    }
}
'@
    try { Add-Type -TypeDefinition $chromeCSharp -Language CSharp -ErrorAction Stop } catch {}
}

function Get-SystemIsDarkTheme {
    [CmdletBinding()]
    param()
    try {
        $regPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize'
        if (Test-Path -Path $regPath) {
            $val = Get-ItemPropertyValue -Path $regPath -Name 'AppsUseLightTheme' -ErrorAction Stop
            return ([int]$val -eq 0)
        }
    } catch {}
    return $true
}

function Set-StandardGuiTheme {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Window]$Window,

        [Parameter(Mandatory = $true)]
        [bool]$IsDark,

        [System.Windows.Controls.TextBlock]$ThemeLabel = $null,
        [bool]$IsSystemAuto = $true
    )

    $conv = New-Object System.Windows.Media.BrushConverter
    if ($IsDark) {
        $canvasBrush = New-Object System.Windows.Media.RadialGradientBrush
        $canvasBrush.Center = New-Object System.Windows.Point(0.38, 0.0)
        $canvasBrush.GradientOrigin = New-Object System.Windows.Point(0.38, 0.0)
        $canvasBrush.RadiusX = 0.95
        $canvasBrush.RadiusY = 0.9
        $canvasBrush.GradientStops.Add((New-Object System.Windows.Media.GradientStop ([System.Windows.Media.ColorConverter]::ConvertFromString('#0F1F3D')), 0.0))
        $canvasBrush.GradientStops.Add((New-Object System.Windows.Media.GradientStop ([System.Windows.Media.ColorConverter]::ConvertFromString('#091122')), 0.52))
        $canvasBrush.GradientStops.Add((New-Object System.Windows.Media.GradientStop ([System.Windows.Media.ColorConverter]::ConvertFromString('#05070C')), 1.0))

        $map = @{
            BrushChromeBar      = '#CC070D19'
            BrushHairline       = '#1CFFFFFF'
            BrushCardBg         = '#B30D192E'
            BrushCardBorder     = '#26354D'
            BrushInputBg        = '#C7070D1A'
            BrushLogBg          = '#E6050A14'
            BrushPopupBg        = '#0D192E'
            BrushTextPrimary    = '#F8FAFC'
            BrushTextSecondary  = '#CBD5E1'
            BrushTextMuted      = '#94A3B8'
            BrushAccent         = '#2DD4BF'
            BrushAccentHover    = '#5EEAD4'
            BrushAccentPressed  = '#14B8A6'
            BrushAccentFg       = '#042F2E'
            BrushAccentTint     = '#242DD4BF'
            BrushAccentBorder   = '#6B2DD4BF'
            BrushSecBtnBg       = '#14FFFFFF'
            BrushSecBtnHover    = '#24FFFFFF'
            BrushSecBtnPressed  = '#0DFFFFFF'
            BrushScrollThumb    = '#26354D'
            BrushScrollTrack    = '#050A14'
            BrushDisabledBg     = '#1A2B44'
            BrushOk             = '#34D399'
            BrushOkTint         = '#1F34D399'
            BrushWarn           = '#FBBF24'
            BrushWarnTint       = '#24FBBF24'
            BrushErr            = '#F87171'
            BrushGridHeaderBg   = '#0B1528'
            BrushGridRowBg      = '#091122'
            BrushGridAltRowBg   = '#0C172B'
            BrushGridSelectedBg = '#1E3A5F'
            BrushGridLine       = '#1A2B44'
            BrushDangerBg       = '#26EF4444'
            BrushDangerHover    = '#3CEF4444'
            BrushDangerBorder   = '#66EF4444'
            BrushDangerFg       = '#FCA5A5'
        }
    } else {
        $canvasBrush = $conv.ConvertFromString('#F8F9FF')
        $map = @{
            BrushChromeBar      = '#F2FFFFFF'
            BrushHairline       = '#190F172A'
            BrushCardBg         = '#FFFFFFFF'
            BrushCardBorder     = '#CBD5E1'
            BrushInputBg        = '#F8FAFC'
            BrushLogBg          = '#F1F5F9'
            BrushPopupBg        = '#FFFFFF'
            BrushTextPrimary    = '#0F172A'
            BrushTextSecondary  = '#334155'
            BrushTextMuted      = '#64748B'
            BrushAccent         = '#2563EB'
            BrushAccentHover    = '#1D4ED8'
            BrushAccentPressed  = '#1E40AF'
            BrushAccentFg       = '#FFFFFF'
            BrushAccentTint     = '#DBEAFE'
            BrushAccentBorder   = '#592563EB'
            BrushSecBtnBg       = '#FFFFFF'
            BrushSecBtnHover    = '#F1F5F9'
            BrushSecBtnPressed  = '#E2E8F0'
            BrushScrollThumb    = '#CBD5E1'
            BrushScrollTrack    = '#F1F5F9'
            BrushDisabledBg     = '#E2E8F0'
            BrushOk             = '#059669'
            BrushOkTint         = '#D1FAE5'
            BrushWarn           = '#B45309'
            BrushWarnTint       = '#FEF3C7'
            BrushErr            = '#DC2626'
            BrushGridHeaderBg   = '#F1F5F9'
            BrushGridRowBg      = '#FFFFFF'
            BrushGridAltRowBg   = '#F8FAFC'
            BrushGridSelectedBg = '#DBEAFE'
            BrushGridLine       = '#E2E8F0'
            BrushDangerBg       = '#FEE2E2'
            BrushDangerHover    = '#FECACA'
            BrushDangerBorder   = '#FCA5A5'
            BrushDangerFg       = '#B91C1C'
        }
    }

    if ($canvasBrush.CanFreeze) { $canvasBrush.Freeze() }
    $Window.Background = $canvasBrush
    $Window.Resources['BrushCanvas'] = $canvasBrush
    foreach ($key in $map.Keys) {
        $b = $conv.ConvertFromString($map[$key])
        if ($b.CanFreeze) { $b.Freeze() }
        $Window.Resources[$key] = $b
    }

    if ($null -ne $ThemeLabel) {
        $modeTag = if ($IsSystemAuto) { 'System' } else { 'Manual' }
        $toneTag = if ($IsDark) { 'Dark' } else { 'Light' }
        $ThemeLabel.Text = "Theme: $modeTag ($toneTag)"
    }

    try {
        $helper = New-Object System.Windows.Interop.WindowInteropHelper($Window)
        if ($helper.Handle -ne [IntPtr]::Zero -and ('Win11ChromeHelper' -as [type])) {
            [Win11ChromeHelper]::ApplyWindowChrome($helper.Handle, $IsDark)
        }
    } catch {}
}

try {
    try {
        Add-Type -Name Win32Console -Namespace Win32Helpers -MemberDefinition @"
        [DllImport("kernel32.dll")]
        public static extern IntPtr GetConsoleWindow();
        [DllImport("user32.dll")]
        public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
"@ -ErrorAction Stop
    } catch {}
    $consoleHwnd = [Win32Helpers.Win32Console]::GetConsoleWindow()
    if ($consoleHwnd -ne [IntPtr]::Zero) {
        [void][Win32Helpers.Win32Console]::ShowWindow($consoleHwnd, 0) # 0 = SW_HIDE
    }
} catch {
    Write-Verbose "Console window handle hide skipped."
}

# -------------------------------------------------------------------------
# Ensure Reports & Log Directories Exist
# -------------------------------------------------------------------------
$global:ReportsDirectory = if (-not [string]::IsNullOrWhiteSpace($ExportCsvPath)) {
    $ExportCsvPath
} elseif (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
    Join-Path $PSScriptRoot "Reports"
} else {
    $desktopDir = [Environment]::GetFolderPath('Desktop')
    if ([string]::IsNullOrWhiteSpace($desktopDir)) { $desktopDir = Join-Path $env:USERPROFILE 'Desktop' }
    Join-Path $desktopDir "SharedMailboxReports"
}
if (-not (Test-Path $global:ReportsDirectory)) {
    New-Item -ItemType Directory -Path $global:ReportsDirectory -Force | Out-Null
}

$global:LogDirectory = "C:\Logs\SharedMailboxAccessViewer"
try {
    if (-not (Test-Path $global:LogDirectory)) {
        New-Item -ItemType Directory -Path $global:LogDirectory -Force -ErrorAction Stop | Out-Null
    }
} catch {
    $global:LogDirectory = Join-Path $env:LOCALAPPDATA "Logs\SharedMailboxAccessViewer"
    if (-not (Test-Path $global:LogDirectory)) {
        try {
            New-Item -ItemType Directory -Path $global:LogDirectory -Force -ErrorAction Stop | Out-Null
        } catch {}
    }
}
$global:LogFilePath = Join-Path $global:LogDirectory ("SharedMailboxAccessViewer_{0}.log" -f (Get-Date -Format "dd-MM-yy"))

# -------------------------------------------------------------------------
# Data Models for WPF DataGrids
# -------------------------------------------------------------------------
class DirectoryUserItem {
    [bool]$IsSelected = $false
    [string]$DisplayName
    [string]$UserPrincipalName
    [string]$PrimarySmtpAddress
    [string]$Alias
    [string]$Name
    [string]$ExternalDirectoryObjectId
    [string]$DistinguishedName
    [string]$RecipientTypeDetails
    [string]$MailboxCategory
    [bool]$AccountDisabled = $false
    [bool]$IsDisabledUser = $false
    [string]$AccountStatus = "Enabled"
}

class MailboxAccessResultItem {
    [string]$UserDisplayName
    [string]$UserPrincipalName
    [string]$UserAccountStatus
    [string]$UserType
    [string]$MailboxDisplayName
    [string]$MailboxEmail
    [string]$MailboxUPN
    [string]$MailboxType
    [string]$FullAccess     # "Yes" or "-"
    [string]$SendAs         # "Yes" or "-"
    [string]$SendOnBehalf   # "Yes" or "-"
    [string]$PermissionsSummary
    [string]$GALStatus      # "Visible" or "Hidden"
}

# -------------------------------------------------------------------------
# Global State & Collections
# -------------------------------------------------------------------------
$global:UserCollection   = [System.Collections.ObjectModel.ObservableCollection[DirectoryUserItem]]::new()
$global:AccessCollection = [System.Collections.ObjectModel.ObservableCollection[MailboxAccessResultItem]]::new()

$global:AllMailboxes      = @()
$global:SharedMailboxes   = @()
$global:UserMailboxes     = @()
$global:DisabledUsers     = @()
$global:FullIndexResults  = @()
$global:CurrentViewMode   = "Single"
$global:CurrentExportSlug = "User"

# Cache: UserUPN (lowercase)|incUser=<bool> -> List[MailboxAccessResultItem]
$global:UserAccessCache  = @{}
$global:IsFullIndexBuilt = $false
$global:IsBusy           = $false
$global:CancelRequested  = $false

# -------------------------------------------------------------------------
# UI & Dispatcher Helpers
# -------------------------------------------------------------------------
function Initialize-StandardGuiWindow {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Window]$Window,
        [double]$MinWidth = 860,
        [double]$MinHeight = 640
    )

    $fontFiles = @('Figtree-Regular.ttf', 'Figtree-SemiBold.ttf', 'Figtree-Bold.ttf')
    $fontDir = $null

    if ($PSScriptRoot) {
        $probe = $PSScriptRoot
        for ($i = 0; $i -le 5; $i++) {
            if ([string]::IsNullOrWhiteSpace($probe)) { break }
            $candidateDir = Join-Path -Path $probe -ChildPath 'assets\fonts'
            $candidateRegular = Join-Path -Path $candidateDir -ChildPath 'Figtree-Regular.ttf'
            if (Test-Path -Path $candidateRegular -PathType Leaf) {
                $fontDir = $candidateDir
                break
            }
            $probe = Split-Path -Path $probe -Parent
        }
    }

    if (-not $fontDir) {
        $cacheFontDir = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'PowerShellGui\fonts'
        $cachedRegular = Join-Path -Path $cacheFontDir -ChildPath 'Figtree-Regular.ttf'
        if (-not (Test-Path -Path $cachedRegular -PathType Leaf)) {
            try {
                if (-not (Test-Path -Path $cacheFontDir)) {
                    New-Item -Path $cacheFontDir -ItemType Directory -Force | Out-Null
                }
                [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
                $prevProgress = $ProgressPreference
                $ProgressPreference = 'SilentlyContinue'
                try {
                    $baseUrl = 'https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/assets/fonts/'
                    foreach ($f in $fontFiles) {
                        $dest = Join-Path -Path $cacheFontDir -ChildPath $f
                        if (-not (Test-Path -Path $dest -PathType Leaf)) {
                            Invoke-WebRequest -Uri ($baseUrl + $f) -OutFile $dest -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
                        }
                    }
                } finally {
                    $ProgressPreference = $prevProgress
                }
            } catch {
                Write-Verbose "Figtree font download skipped (offline fallback): $($_.Exception.Message)"
            }
        }
        if (Test-Path -Path $cachedRegular -PathType Leaf) {
            $fontDir = $cacheFontDir
        }
    }

    if ($fontDir) {
        try {
            $resolvedFontDir = (Resolve-Path -Path $fontDir -ErrorAction Stop).Path
            $fontUri = ([System.Uri]::new((Join-Path -Path $resolvedFontDir -ChildPath ''))).AbsoluteUri
            $Window.FontFamily = New-Object System.Windows.Media.FontFamily ("$($fontUri)#Figtree, Segoe UI Variable, Segoe UI")
        } catch {
            $Window.FontFamily = New-Object System.Windows.Media.FontFamily ('Segoe UI Variable, Segoe UI')
        }
    } else {
        $Window.FontFamily = New-Object System.Windows.Media.FontFamily ('Segoe UI Variable, Segoe UI')
    }

    $workArea = [System.Windows.SystemParameters]::WorkArea
    $targetWidth  = [Math]::Round([Math]::Min($workArea.Width - 24,  [Math]::Max(860, [Math]::Min(1440, $workArea.Width * 0.70))))
    $targetHeight = [Math]::Round([Math]::Min($workArea.Height - 24, [Math]::Max(640, [Math]::Min(900,  $workArea.Height * 0.80))))

    $Window.WindowStartupLocation = 'Manual'
    $Window.Width  = $targetWidth
    $Window.Height = $targetHeight
    $Window.MinWidth  = [Math]::Min($MinWidth, $targetWidth)
    $Window.MinHeight = [Math]::Min($MinHeight, $targetHeight)
    $Window.Left = [Math]::Round($workArea.Left + (($workArea.Width - $targetWidth) / 2))
    $Window.Top  = [Math]::Round($workArea.Top + (($workArea.Height - $targetHeight) / 2))
    $Window.ResizeMode = 'CanResize'
}

function Invoke-DoEvent {
    $frame = [System.Windows.Threading.DispatcherFrame]::new()
    [System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
        [System.Windows.Threading.DispatcherPriority]::Background,
        [Action[System.Windows.Threading.DispatcherFrame]]{ param($f) $f.Continue = $false },
        $frame
    ) | Out-Null
    [System.Windows.Threading.Dispatcher]::PushFrame($frame)
}

function Write-AppLog {
    param (
        [string]$Message,
        [ValidateSet("INFO", "SUCCESS", "WARN", "ERROR")]
        [string]$Level = "INFO"
    )

    $timestamp = (Get-Date).ToString("HH:mm:ss")
    $fullTimestamp = (Get-Date).ToString("dd/MM/yy HH:mm:ss")
    $logLine = "[$timestamp] [$Level] $Message"
    $fileLine = "[$fullTimestamp] [$Level] $Message"

    try {
        Add-Content -Path $global:LogFilePath -Value $fileLine -Encoding UTF8 -ErrorAction Stop
    } catch {
        Write-Verbose "Could not write to log file."
    }

    if ($null -ne $txtLog) {
        $txtLog.AppendText("$logLine`r`n")
        $txtLog.ScrollToEnd()
        Invoke-DoEvent
    } else {
        Write-Verbose $logLine
    }
}

function Update-AppProgress {
    param (
        [int]$Percent,
        [string]$Status
    )
    if ($null -ne $progressBar) {
        $progressBar.Value = [Math]::Min(100, [Math]::Max(0, $Percent))
    }
    if ($null -ne $lblProgress) {
        $lblProgress.Text = $Status
    }
    Invoke-DoEvent
}

function Set-BusyState {
    param ([bool]$Busy)
    $global:IsBusy = $Busy
    if ($null -ne $btnConnect)         { $btnConnect.IsEnabled = -not $Busy }
    if ($null -ne $btnReloadMailboxes) { $btnReloadMailboxes.IsEnabled = -not $Busy }
    if ($null -ne $btnFullReview)      { $btnFullReview.IsEnabled = -not $Busy }
    if ($null -ne $btnReviewDisabled)  { $btnReviewDisabled.IsEnabled = -not $Busy }
    if ($null -ne $btnCheckUser)       { $btnCheckUser.IsEnabled = -not $Busy }
    if ($null -ne $btnSelectFiltered)  { $btnSelectFiltered.IsEnabled = -not $Busy }
    if ($null -ne $btnSelectDisabled)  { $btnSelectDisabled.IsEnabled = -not $Busy }
    if ($null -ne $btnClearSelection)  { $btnClearSelection.IsEnabled = -not $Busy }
    if ($null -ne $btnExportUserCsv)   { $btnExportUserCsv.IsEnabled = -not $Busy }
    if ($null -ne $btnExportAllCsv)    { $btnExportAllCsv.IsEnabled = -not $Busy }
    if ($null -ne $btnCancel)          { $btnCancel.IsEnabled = $Busy }
    Invoke-DoEvent
}

# -------------------------------------------------------------------------
# Exchange Online Connection & Directory Loading
# -------------------------------------------------------------------------
function Connect-ExchangeService {
    param (
        [switch]$ForceNewSignIn
    )

    Write-AppLog "Checking Exchange Online PowerShell module and session..." "INFO"

    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        [System.Windows.MessageBox]::Show(
            "The 'ExchangeOnlineManagement' module is not installed.`r`n`r`nRun this in PowerShell to install it:`r`nInstall-Module ExchangeOnlineManagement -Scope CurrentUser",
            "Missing Module",
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Warning
        ) | Out-Null
        Write-AppLog "ExchangeOnlineManagement module not found." "ERROR"
        return $false
    }

    try {
        Import-Module ExchangeOnlineManagement -ErrorAction Stop
    } catch {}

    if ($ForceNewSignIn) {
        try {
            Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null
        } catch {
            Write-Verbose "Disconnected previous Exchange Online session."
        }
    } else {
        # Check if already connected
        try {
            $connInfo = @(Get-ConnectionInformation -ErrorAction Stop | Where-Object { $_.State -eq 'Connected' })
            if ($connInfo.Count -gt 0) {
                $acct = if ($connInfo[0].UserPrincipalName) { $connInfo[0].UserPrincipalName } else { "Connected Session" }
                Update-ConnectionBadge -Connected $true -Account $acct
                Write-AppLog "Already connected to Exchange Online as $acct." "SUCCESS"
                return $true
            }
        } catch {
            Write-Verbose "No existing Exchange Online connection detected."
        }
    }

    Write-AppLog "Opening native Microsoft interactive sign-in dialog..." "INFO"
    Update-AppProgress 10 "Waiting for interactive sign-in dialog..."

    try {
        # Native interactive popup sign-in (WAM / Embedded dialog - does NOT open web browser)
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop

        $connInfo = @(try { Get-ConnectionInformation -ErrorAction Stop } catch {})
        $acct = if ($connInfo.Count -gt 0 -and $connInfo[0].UserPrincipalName) { $connInfo[0].UserPrincipalName } else { "Connected" }
        Update-ConnectionBadge -Connected $true -Account $acct
        Write-AppLog "Successfully signed in to Exchange Online as $acct." "SUCCESS"
        return $true
    } catch {
        Update-ConnectionBadge -Connected $false -Account "Disconnected"
        Write-AppLog "Exchange Online sign-in failed: $($_.Exception.Message)" "ERROR"
        [System.Windows.MessageBox]::Show(
            "Failed to sign in to Exchange Online:`r`n$($_.Exception.Message)",
            "Sign-In Failed",
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Error
        ) | Out-Null
        return $false
    } finally {
        if ($null -ne $window) {
            $window.Activate() | Out-Null
            Invoke-DoEvent
        }
    }
}

function Update-ConnectionBadge {
    param (
        [bool]$Connected,
        [string]$Account
    )
    if ($Connected) {
        $bdgConnection.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'BrushOkTint')
        $bdgConnection.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'BrushOk')
        $lblConnectionStatus.Text = "Connected: $Account"
        $lblConnectionStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushTextPrimary')
        $btnConnect.Content = "Reconnect / Switch"
    } else {
        $bdgConnection.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'BrushSecBtnBg')
        $bdgConnection.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'BrushCardBorder')
        $lblConnectionStatus.Text = "Not Signed In"
        $lblConnectionStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushTextMuted')
        $btnConnect.Content = "Sign In to Exchange Online"
    }
    Invoke-DoEvent
}

function Import-TenancyMailbox {
    param (
        [switch]$ForceNewSignIn
    )
    if (-not (Connect-ExchangeService -ForceNewSignIn:$ForceNewSignIn)) { return }

    Set-BusyState $true
    try {
        $global:CancelRequested = $false
        $global:UserAccessCache.Clear()
        $global:FullIndexResults = @()
        $global:IsFullIndexBuilt = $false
        Update-IndexBadge

        Write-AppLog "Fetching all User and Shared Mailboxes (including AccountDisabled state) from Exchange Online..." "INFO"
        Update-AppProgress 25 "Loading users and shared mailboxes from Exchange Online..."

        $props = @(
            "DisplayName",
            "PrimarySmtpAddress",
            "UserPrincipalName",
            "Alias",
            "Name",
            "ExternalDirectoryObjectId",
            "DistinguishedName",
            "RecipientTypeDetails",
            "HiddenFromAddressListsEnabled",
            "GrantSendOnBehalfTo",
            "AccountDisabled"
        )

        $rawMailboxes = @(Get-EXOMailbox -RecipientTypeDetails UserMailbox,SharedMailbox -Properties $props -ResultSize Unlimited -ErrorAction Stop |
            Sort-Object DisplayName)

        $global:AllMailboxes    = $rawMailboxes
        $global:SharedMailboxes = @($rawMailboxes | Where-Object { $_.RecipientTypeDetails -eq "SharedMailbox" })
        $global:UserMailboxes   = @($rawMailboxes | Where-Object { $_.RecipientTypeDetails -eq "UserMailbox" })
        $global:DisabledUsers   = @($global:UserMailboxes | Where-Object { [bool]$_.AccountDisabled })

        Set-UserListGrid

        Write-AppLog "Loaded $($global:UserMailboxes.Count) User Mailboxes ($($global:DisabledUsers.Count) disabled) and $($global:SharedMailboxes.Count) Shared Mailboxes." "SUCCESS"
        Update-AppProgress 100 "Ready - Select users, click Review All Disabled Accounts, or run Full Tenant Review."
    } catch {
        Write-AppLog "Error loading mailboxes: $($_.Exception.Message)" "ERROR"
        Update-AppProgress 0 "Error loading mailboxes."
    } finally {
        Set-BusyState $false
    }
}

function Set-UserListGrid {
    $checkedUpns = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($existing in $global:UserCollection) {
        if ($existing.IsSelected -and -not [string]::IsNullOrWhiteSpace($existing.UserPrincipalName)) {
            [void]$checkedUpns.Add($existing.UserPrincipalName)
        }
    }

    $global:UserCollection.Clear()

    $filterIdx = if ($null -ne $cmbUserFilter) { $cmbUserFilter.SelectedIndex } else { 0 }
    $sourceList = switch ($filterIdx) {
        1 { @($global:UserMailboxes | Where-Object { [bool]$_.AccountDisabled }) }
        2 { @($global:UserMailboxes | Where-Object { -not [bool]$_.AccountDisabled }) }
        3 { $global:AllMailboxes }
        default { $global:UserMailboxes }
    }

    foreach ($mb in $sourceList) {
        $isShared   = ($mb.RecipientTypeDetails -eq "SharedMailbox")
        $isDisabled = [bool]$mb.AccountDisabled

        $item = [DirectoryUserItem]::new()
        $item.DisplayName               = if ($mb.DisplayName) { "$($mb.DisplayName)" } else { "$($mb.Name)" }
        $item.UserPrincipalName         = "$($mb.UserPrincipalName)"
        $item.PrimarySmtpAddress        = "$($mb.PrimarySmtpAddress)"
        $item.Alias                     = "$($mb.Alias)"
        $item.Name                      = "$($mb.Name)"
        $item.ExternalDirectoryObjectId = "$($mb.ExternalDirectoryObjectId)"
        $item.DistinguishedName         = "$($mb.DistinguishedName)"
        $item.RecipientTypeDetails      = "$($mb.RecipientTypeDetails)"
        $item.MailboxCategory           = if ($isShared) { "Shared" } else { "User" }
        $item.AccountDisabled           = $isDisabled
        $item.IsDisabledUser            = (-not $isShared -and $isDisabled)
        $item.AccountStatus             = if ($isShared) { "Shared" } elseif ($isDisabled) { "Disabled" } else { "Enabled" }
        $item.IsSelected                = $checkedUpns.Contains($item.UserPrincipalName)
        $global:UserCollection.Add($item)
    }

    Set-UserListFilter
    Update-SelectionActionLabel
}

# -------------------------------------------------------------------------
# Identity Matching, Throttling Retry & Trustee Resolution Helpers
# -------------------------------------------------------------------------
function Get-UserIdentityToken {
    param ([DirectoryUserItem]$User)

    $tokens = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($val in @(
        $User.UserPrincipalName,
        $User.PrimarySmtpAddress,
        $User.DisplayName,
        $User.Alias,
        $User.Name,
        $User.ExternalDirectoryObjectId,
        $User.DistinguishedName
    )) {
        if (-not [string]::IsNullOrWhiteSpace($val)) {
            $tokens.Add($val.Trim()) | Out-Null
        }
    }
    return $tokens
}

function New-DirectoryLookupMap {
    # Maps any identifier (UPN, SMTP, DisplayName, Alias, Name, ExternalId, DN) -> DirectoryUserItem
    $map = @{}
    foreach ($mb in $global:AllMailboxes) {
        $isShared   = ($mb.RecipientTypeDetails -eq "SharedMailbox")
        $isDisabled = [bool]$mb.AccountDisabled

        $u = [DirectoryUserItem]::new()
        $u.DisplayName               = if ($mb.DisplayName) { "$($mb.DisplayName)" } else { "$($mb.Name)" }
        $u.UserPrincipalName         = "$($mb.UserPrincipalName)"
        $u.PrimarySmtpAddress        = "$($mb.PrimarySmtpAddress)"
        $u.Alias                     = "$($mb.Alias)"
        $u.Name                      = "$($mb.Name)"
        $u.ExternalDirectoryObjectId = "$($mb.ExternalDirectoryObjectId)"
        $u.DistinguishedName         = "$($mb.DistinguishedName)"
        $u.RecipientTypeDetails      = "$($mb.RecipientTypeDetails)"
        $u.MailboxCategory           = if ($isShared) { "Shared" } else { "User" }
        $u.AccountDisabled           = $isDisabled
        $u.IsDisabledUser            = (-not $isShared -and $isDisabled)
        $u.AccountStatus             = if ($isShared) { "Shared" } elseif ($isDisabled) { "Disabled" } else { "Enabled" }

        foreach ($key in @(
            $u.UserPrincipalName,
            $u.PrimarySmtpAddress,
            $u.DisplayName,
            $u.Alias,
            $u.Name,
            $u.ExternalDirectoryObjectId,
            $u.DistinguishedName
        )) {
            if (-not [string]::IsNullOrWhiteSpace($key)) {
                $k = $key.Trim().ToLower()
                if (-not $map.ContainsKey($k)) {
                    $map[$k] = $u
                }
            }
        }
    }
    return $map
}

function Invoke-ExoWithRetry {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [scriptblock]$ScriptBlock,

        [int]$MaxAttempts = 3,
        [string]$OperationName = "Exchange Online query"
    )

    $attempt = 0
    while ($true) {
        $attempt++
        try {
            return (& $ScriptBlock)
        } catch {
            $msg = $_.Exception.Message
            $isTransient = ($msg -match '(429|TooManyRequests|throttl|ServerBusy|MicroDelay|timeout|timed out|503|504|temporarily unavailable)')
            if (-not $isTransient -or $attempt -ge $MaxAttempts -or $global:CancelRequested) {
                throw
            }

            $delayMs = 2000 * $attempt
            Write-AppLog "Throttling/transient response during $OperationName; retrying in $($delayMs / 1000)s (attempt $($attempt + 1)/$MaxAttempts)..." "WARN"
            $elapsed = 0
            while ($elapsed -lt $delayMs) {
                if ($global:CancelRequested) { break }
                Start-Sleep -Milliseconds 200
                $elapsed += 200
                Invoke-DoEvent
            }
            if ($global:CancelRequested) { throw }
        }
    }
}

function Resolve-ExternalTrustee {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Trustee,

        [Parameter(Mandatory = $true)]
        [hashtable]$Cache
    )

    $trimmed = $Trustee.Trim()
    if ([string]::IsNullOrWhiteSpace($trimmed)) { return $null }

    # Skip built-in Exchange / NT system accounts
    $systemNames = @(
        'SELF',
        'Creator Owner',
        'Organization Management',
        'Discovery Management',
        'Exchange Trusted Subsystem',
        'Exchange Servers',
        'Exchange Windows Permissions',
        'Public Folder Management',
        'Recipient Management',
        'Records Management',
        'Help Desk',
        'Hygiene Management',
        'Compliance Management',
        'Delegated Setup',
        'View-Only Organization Management',
        'Domain Admins',
        'Enterprise Admins'
    )
    if ($trimmed -like 'NT AUTHORITY\*' -or $trimmed -like 'S-1-5-*' -or ($systemNames -contains $trimmed)) {
        return $null
    }

    $cacheKey = $trimmed.ToLower()
    if ($Cache.ContainsKey($cacheKey)) {
        return $Cache[$cacheKey]
    }

    $resolved = [DirectoryUserItem]::new()
    $resolved.DisplayName          = $trimmed
    $resolved.UserPrincipalName    = $trimmed
    $resolved.PrimarySmtpAddress   = $trimmed
    $resolved.RecipientTypeDetails = "Unresolved"
    $resolved.MailboxCategory      = "Non-Mailbox / External"
    $resolved.AccountDisabled      = $false
    $resolved.IsDisabledUser       = $false
    $resolved.AccountStatus        = "Unknown"

    try {
        $rec = Invoke-ExoWithRetry -OperationName "Get-EXORecipient ($trimmed)" -ScriptBlock {
            Get-EXORecipient -Identity $trimmed -Properties DisplayName,PrimarySmtpAddress,RecipientTypeDetails -ErrorAction Stop
        }
        if ($null -ne $rec) {
            $rType = "$($rec.RecipientTypeDetails)"
            $resolved.DisplayName          = if ($rec.DisplayName) { "$($rec.DisplayName)" } else { $trimmed }
            $resolved.PrimarySmtpAddress   = if ($rec.PrimarySmtpAddress) { "$($rec.PrimarySmtpAddress)" } else { $trimmed }
            $resolved.UserPrincipalName    = if ($rec.PrimarySmtpAddress) { "$($rec.PrimarySmtpAddress)" } else { $trimmed }
            $resolved.RecipientTypeDetails = $rType

            if ($rType -like '*Group*') {
                $resolved.MailboxCategory = "Security Group"
                $resolved.AccountStatus   = "Group"
            } elseif ($rType -eq 'SharedMailbox') {
                $resolved.MailboxCategory = "Shared Mailbox"
                $resolved.AccountStatus   = "Shared"
            } elseif ($rType -eq 'MailUser' -or $rType -eq 'User' -or $rType -eq 'UserMailbox') {
                $resolved.MailboxCategory = if ($rType -eq 'MailUser') { "Mail User" } elseif ($rType -eq 'UserMailbox') { "User Mailbox" } else { "Non-Mailbox User" }
                $resolved.AccountStatus   = "Enabled"
                try {
                    $exoUser = Invoke-ExoWithRetry -OperationName "Get-User ($trimmed)" -ScriptBlock {
                        Get-User -Identity $trimmed -ErrorAction Stop
                    }
                    if ($null -ne $exoUser) {
                        $isUserDisabled = $false
                        if ($exoUser.PSObject.Properties['AccountDisabled'] -and [bool]$exoUser.AccountDisabled) {
                            $isUserDisabled = $true
                        } elseif ($exoUser.PSObject.Properties['UserAccountControl'] -and "$($exoUser.UserAccountControl)" -like '*AccountDisabled*') {
                            $isUserDisabled = $true
                        }
                        if ($exoUser.UserPrincipalName) { $resolved.UserPrincipalName = "$($exoUser.UserPrincipalName)" }
                        $resolved.AccountDisabled = $isUserDisabled
                        $resolved.IsDisabledUser  = $isUserDisabled
                        $resolved.AccountStatus   = if ($isUserDisabled) { "Disabled" } else { "Enabled" }
                    }
                } catch {
                    Write-Verbose "Get-User account state lookup skipped for $trimmed"
                }
            } else {
                $resolved.MailboxCategory = $rType
                $resolved.AccountStatus   = "Unknown"
            }
        }
    } catch {
        Write-Verbose "Get-EXORecipient fallback for unresolved trustee $trimmed"
    }

    $Cache[$cacheKey] = $resolved
    return $resolved
}

function Update-IndexBadge {
    if ($global:IsFullIndexBuilt) {
        $bdgIndexStatus.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'BrushAccentTint')
        $bdgIndexStatus.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'BrushAccent')
        $lblIndexStatus.Text = "Full Tenant Cache Ready (0ms Lookup)"
        $lblIndexStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushAccent')
    } else {
        $bdgIndexStatus.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'BrushSecBtnBg')
        $bdgIndexStatus.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'BrushCardBorder')
        $lblIndexStatus.Text = "On-Demand Mode (Select user or run Review)"
        $lblIndexStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushTextMuted')
    }
    Invoke-DoEvent
}

function Update-SelectionActionLabel {
    $checkedCount = @($global:UserCollection | Where-Object { $_.IsSelected }).Count
    $gridSelCount = if ($null -ne $dgUsers) { @($dgUsers.SelectedItems).Count } else { 0 }

    if ($null -ne $btnCheckUser) {
        if ($checkedCount -gt 1) {
            $btnCheckUser.Content = "Check Selected Users ($checkedCount)"
        } elseif ($checkedCount -eq 1) {
            $btnCheckUser.Content = "Check Selected User (1 Ticked)"
        } elseif ($gridSelCount -gt 1) {
            $btnCheckUser.Content = "Check Selected Users ($gridSelCount)"
        } else {
            $btnCheckUser.Content = "Check Selected User"
        }
    }
    Set-UserListFilter
}

# -------------------------------------------------------------------------
# Core Engine 1: Check Single Selected User
# -------------------------------------------------------------------------
function Get-SingleUserMailboxAccess {
    param (
        [DirectoryUserItem]$SelectedUser,
        [bool]$ForceRefresh = $false
    )

    if ($null -eq $SelectedUser) {
        Write-AppLog "Please select a user from the list first." "WARN"
        return
    }

    $includeUserMailboxes = ($null -ne $chkIncludeUserMailboxes -and [bool]$chkIncludeUserMailboxes.IsChecked)
    $cacheKey = "$($SelectedUser.UserPrincipalName.ToLower())|incUser=$includeUserMailboxes"
    $subtitle = "$($SelectedUser.UserPrincipalName)  |  $($SelectedUser.RecipientTypeDetails)  |  Status: $($SelectedUser.AccountStatus)"
    $slug = ($SelectedUser.UserPrincipalName -replace '[^a-zA-Z0-9._-]', '_')

    # Use cached results if available and not forcing refresh
    if (-not $ForceRefresh -and $global:UserAccessCache.ContainsKey($cacheKey)) {
        Show-AccessReviewResult -Title $SelectedUser.DisplayName -Subtitle $subtitle -Results $global:UserAccessCache[$cacheKey] -ViewMode "Single" -ExportSlug $slug
        Write-AppLog "Displayed cached access results for $($SelectedUser.DisplayName) ($($global:UserAccessCache[$cacheKey].Count) mailbox(es))." "INFO"
        return
    }

    if (-not (Connect-ExchangeService)) { return }

    Set-BusyState $true
    try {
        $global:CancelRequested = $false
        $userTokens = Get-UserIdentityToken -User $SelectedUser
        $targetPool = if ($includeUserMailboxes) { $global:AllMailboxes } else { $global:SharedMailboxes }

        if ($targetPool.Count -eq 0) {
            Write-AppLog "No mailboxes loaded yet. Loading mailboxes first..." "INFO"
            Import-TenancyMailbox
            $targetPool = if ($includeUserMailboxes) { $global:AllMailboxes } else { $global:SharedMailboxes }
        }

        Write-AppLog "Checking mailbox access for $($SelectedUser.DisplayName) <$($SelectedUser.UserPrincipalName)> across $($targetPool.Count) mailboxes..." "INFO"

        # Map of Mailbox PrimarySmtpAddress (lower) -> hashtable of flags
        $mailboxMap = @{}
        foreach ($mb in $targetPool) {
            # Skip user's own mailbox
            if ($mb.UserPrincipalName -ieq $SelectedUser.UserPrincipalName) { continue }
            $key = "$($mb.PrimarySmtpAddress)".ToLower()
            if ([string]::IsNullOrWhiteSpace($key)) { $key = "$($mb.UserPrincipalName)".ToLower() }

            $mailboxMap[$key] = @{
                Mailbox      = $mb
                FullAccess   = $false
                SendAs       = $false
                SendOnBehalf = $false
            }
        }

        # 1. Check Send on Behalf (Instant from cached GrantSendOnBehalfTo property)
        Update-AppProgress 10 "Checking Send on Behalf permissions..."
        foreach ($entry in $mailboxMap.Values) {
            $mb = $entry.Mailbox
            if ($mb.GrantSendOnBehalfTo -and $mb.GrantSendOnBehalfTo.Count -gt 0) {
                foreach ($sob in $mb.GrantSendOnBehalfTo) {
                    if ($userTokens.Contains("$sob".Trim())) {
                        $entry.SendOnBehalf = $true
                        break
                    }
                }
            }
        }

        # 2. Check Send As (Fast tenant-wide query by Trustee, with per-mailbox fallback)
        Update-AppProgress 20 "Querying Send As permissions for $($SelectedUser.UserPrincipalName)..."
        $sendAsQueriedBulk = $false
        try {
            $sendAsPerms = @(Invoke-ExoWithRetry -OperationName "Get-EXORecipientPermission (Trustee)" -ScriptBlock {
                Get-EXORecipientPermission -Trustee $SelectedUser.UserPrincipalName -ResultSize Unlimited -ErrorAction Stop
            } | Where-Object { $_.AccessRights -contains "SendAs" -and -not $_.IsInherited })
            $sendAsQueriedBulk = $true

            # Match returned Identity to our mailbox pool
            $identityLookup = @{}
            foreach ($entry in $mailboxMap.Values) {
                $m = $entry.Mailbox
                foreach ($idVal in @($m.PrimarySmtpAddress, $m.UserPrincipalName, $m.DisplayName, $m.Name, $m.Alias, $m.ExternalDirectoryObjectId, $m.DistinguishedName)) {
                    if (-not [string]::IsNullOrWhiteSpace($idVal)) {
                        $identityLookup["$idVal".Trim().ToLower()] = $entry
                    }
                }
            }

            foreach ($sp in $sendAsPerms) {
                $idStr = "$($sp.Identity)".Trim().ToLower()
                if ($identityLookup.ContainsKey($idStr)) {
                    $identityLookup[$idStr].SendAs = $true
                }
            }
        } catch {
            Write-AppLog "Bulk SendAs query fallback triggered; will check per mailbox." "INFO"
        }

        # 3. Check Full Access (and SendAs if bulk wasn't used) across target mailboxes
        $total = $targetPool.Count
        $current = 0
        $sw = [System.Diagnostics.Stopwatch]::StartNew()

        foreach ($mb in $targetPool) {
            if ($global:CancelRequested) {
                Write-AppLog "Check cancelled by user." "WARN"
                break
            }

            $current++
            if ($mb.UserPrincipalName -ieq $SelectedUser.UserPrincipalName) { continue }

            $pct = 25 + [int](($current / [Math]::Max(1, $total)) * 70)
            if ($current % 3 -eq 0 -or $current -eq $total) {
                $elapsedStr = $sw.Elapsed.ToString("mm\:ss")
                Update-AppProgress $pct "Checking mailbox $current of $total ($($mb.DisplayName)) | Elapsed $elapsedStr"
            }

            $key = "$($mb.PrimarySmtpAddress)".ToLower()
            if ([string]::IsNullOrWhiteSpace($key)) { $key = "$($mb.UserPrincipalName)".ToLower() }
            $entry = $mailboxMap[$key]
            if ($null -eq $entry) { continue }

            $mbIdentity = if ($mb.PrimarySmtpAddress) { "$($mb.PrimarySmtpAddress)" } else { "$($mb.UserPrincipalName)" }

            # FullAccess check for this specific user
            try {
                $faPerms = @(Invoke-ExoWithRetry -OperationName "Get-EXOMailboxPermission ($mbIdentity)" -ScriptBlock {
                    Get-EXOMailboxPermission -Identity $mbIdentity -User $SelectedUser.UserPrincipalName -ErrorAction Stop
                } | Where-Object { $_.AccessRights -contains "FullAccess" -and -not $_.IsInherited -and -not $_.Deny })
                if ($faPerms.Count -gt 0) {
                    $entry.FullAccess = $true
                }
            } catch {
                Write-Verbose "FullAccess query skipped for $mbIdentity"
            }

            # Fallback SendAs check if bulk Trustee query failed
            if (-not $sendAsQueriedBulk) {
                try {
                    $saPerms = @(Invoke-ExoWithRetry -OperationName "Get-EXORecipientPermission ($mbIdentity)" -ScriptBlock {
                        Get-EXORecipientPermission -Identity $mbIdentity -Trustee $SelectedUser.UserPrincipalName -ErrorAction Stop
                    } | Where-Object { $_.AccessRights -contains "SendAs" })
                    if ($saPerms.Count -gt 0) {
                        $entry.SendAs = $true
                    }
                } catch {
                    Write-Verbose "SendAs query skipped for $mbIdentity"
                }
            }
        }

        # Build results list
        $results = [System.Collections.Generic.List[MailboxAccessResultItem]]::new()
        foreach ($entry in $mailboxMap.Values) {
            if ($entry.FullAccess -or $entry.SendAs -or $entry.SendOnBehalf) {
                $mb = $entry.Mailbox
                $permParts = [System.Collections.Generic.List[string]]::new()
                if ($entry.FullAccess)   { $permParts.Add("FullAccess") }
                if ($entry.SendAs)       { $permParts.Add("SendAs") }
                if ($entry.SendOnBehalf) { $permParts.Add("SendOnBehalf") }

                $ri = [MailboxAccessResultItem]::new()
                $ri.UserDisplayName    = $SelectedUser.DisplayName
                $ri.UserPrincipalName  = $SelectedUser.UserPrincipalName
                $ri.UserAccountStatus  = $SelectedUser.AccountStatus
                $ri.UserType           = if ($SelectedUser.RecipientTypeDetails -eq "SharedMailbox") { "Shared Mailbox" } else { "User Mailbox" }
                $ri.MailboxDisplayName = if ($mb.DisplayName) { "$($mb.DisplayName)" } else { "$($mb.Name)" }
                $ri.MailboxEmail       = "$($mb.PrimarySmtpAddress)"
                $ri.MailboxUPN         = "$($mb.UserPrincipalName)"
                $ri.MailboxType        = if ($mb.RecipientTypeDetails -eq "SharedMailbox") { "Shared Mailbox" } else { "User Mailbox" }
                $ri.FullAccess         = if ($entry.FullAccess)   { "Yes" } else { "-" }
                $ri.SendAs             = if ($entry.SendAs)       { "Yes" } else { "-" }
                $ri.SendOnBehalf       = if ($entry.SendOnBehalf) { "Yes" } else { "-" }
                $ri.PermissionsSummary = ($permParts -join ", ")
                $ri.GALStatus          = if ([bool]$mb.HiddenFromAddressListsEnabled) { "Hidden" } else { "Visible" }
                $results.Add($ri)
            }
        }

        $sortedResults = @($results | Sort-Object MailboxDisplayName)
        $global:UserAccessCache[$cacheKey] = $sortedResults

        Show-AccessReviewResult -Title $SelectedUser.DisplayName -Subtitle $subtitle -Results $sortedResults -ViewMode "Single" -ExportSlug $slug
        Update-AppProgress 100 "Completed check for $($SelectedUser.DisplayName): Found $($sortedResults.Count) mailbox(es)."
        Write-AppLog "Found $($sortedResults.Count) mailbox(es) accessible by $($SelectedUser.DisplayName)." "SUCCESS"
    } finally {
        Set-BusyState $false
    }
}

# -------------------------------------------------------------------------
# Core Engine 2: Full Tenant Index & Review Workflows
# -------------------------------------------------------------------------
function Initialize-SharedMailboxIndex {
    [CmdletBinding()]
    param(
        [switch]$SkipConfirmation
    )

    if (-not (Connect-ExchangeService)) { return $false }

    if ($global:AllMailboxes.Count -eq 0) {
        Import-TenancyMailbox
    }

    $includeUserMailboxes = ($null -ne $chkIncludeUserMailboxes -and [bool]$chkIncludeUserMailboxes.IsChecked)
    $targetPool = if ($includeUserMailboxes) { $global:AllMailboxes } else { $global:SharedMailboxes }

    if ($targetPool.Count -eq 0) {
        Write-AppLog "No target mailboxes found in tenant." "WARN"
        return $false
    }

    if (-not $SkipConfirmation -and $targetPool.Count -gt 25) {
        $confirm = [System.Windows.MessageBox]::Show(
            "This will scan $($targetPool.Count) mailbox(es) for Full Access, Send As, and Send on Behalf permissions.`r`n`r`nOn larger tenants this may take several minutes. You can click 'Stop' at any time.`r`n`r`nContinue?",
            "Confirm Full Mailbox Scan",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Question
        )
        if ($confirm -ne [System.Windows.MessageBoxResult]::Yes) {
            Write-AppLog "Full tenant mailbox scan cancelled before start." "INFO"
            return $false
        }
    }

    Set-BusyState $true
    try {
        $global:CancelRequested = $false
        $global:UserAccessCache.Clear()
        $global:FullIndexResults = @()
        $global:IsFullIndexBuilt = $false
        Update-IndexBadge

        Write-AppLog "Scanning permissions across $($targetPool.Count) mailboxes (including external/disabled trustees)..." "INFO"
        $userLookup = New-DirectoryLookupMap
        $externalCache = @{}

        # Per-user accumulator: userKeyLower -> @{ mbKey -> @{ User; Mailbox; FullAccess; SendAs; SendOnBehalf } }
        $perUserMap = @{}

        $total = $targetPool.Count
        $i = 0
        $sw = [System.Diagnostics.Stopwatch]::StartNew()

        foreach ($mb in $targetPool) {
            if ($global:CancelRequested) {
                Write-AppLog "Full scan cancelled by user at mailbox $i of $total." "WARN"
                Update-AppProgress 0 "Scan cancelled ($i of $total mailboxes scanned)."
                return $false
            }

            $i++
            $pct = [int](($i / [Math]::Max(1, $total)) * 95)
            $elapsedSec = $sw.Elapsed.TotalSeconds
            $etaText = ""
            if ($i -ge 2 -and $elapsedSec -gt 0.5) {
                $avgSec = $elapsedSec / $i
                $remSpan = [TimeSpan]::FromSeconds([Math]::Max(0, [Math]::Round($avgSec * ($total - $i))))
                $etaText = " | ETA ~$($remSpan.ToString('mm\:ss'))"
            }
            $elapsedStr = $sw.Elapsed.ToString("mm\:ss")
            Update-AppProgress $pct "Scanning $i of $total ($($mb.DisplayName)) | Elapsed $elapsedStr$etaText"

            $mbIdentity = if ($mb.PrimarySmtpAddress) { "$($mb.PrimarySmtpAddress)" } else { "$($mb.UserPrincipalName)" }
            $mbKey = $mbIdentity.ToLower()

            # 1. FullAccess
            try {
                $faList = @(Invoke-ExoWithRetry -OperationName "Get-EXOMailboxPermission ($mbIdentity)" -ScriptBlock {
                    Get-EXOMailboxPermission -Identity $mbIdentity -ErrorAction Stop
                } | Where-Object { $_.AccessRights -contains "FullAccess" -and -not $_.IsInherited -and -not $_.Deny })
                foreach ($p in $faList) {
                    $trustee = "$($p.User)".Trim()
                    if ($trustee -like "NT AUTHORITY\*" -or $trustee -like "S-1-5-*") { continue }
                    $matchedUser = $userLookup[$trustee.ToLower()]
                    if ($null -eq $matchedUser) {
                        $matchedUser = Resolve-ExternalTrustee -Trustee $trustee -Cache $externalCache
                    }
                    if ($null -ne $matchedUser -and $matchedUser.UserPrincipalName -ine $mb.UserPrincipalName) {
                        $uKey = $matchedUser.UserPrincipalName.ToLower()
                        if (-not $perUserMap.ContainsKey($uKey)) { $perUserMap[$uKey] = @{} }
                        if (-not $perUserMap[$uKey].ContainsKey($mbKey)) {
                            $perUserMap[$uKey][$mbKey] = @{ User = $matchedUser; Mailbox = $mb; FullAccess = $false; SendAs = $false; SendOnBehalf = $false }
                        }
                        $perUserMap[$uKey][$mbKey].FullAccess = $true
                    }
                }
            } catch {
                Write-Verbose "FullAccess index skipped for $mbIdentity"
            }

            # 2. SendAs
            try {
                $saList = @(Invoke-ExoWithRetry -OperationName "Get-EXORecipientPermission ($mbIdentity)" -ScriptBlock {
                    Get-EXORecipientPermission -Identity $mbIdentity -ErrorAction Stop
                } | Where-Object { $_.AccessRights -contains "SendAs" -and -not $_.IsInherited })
                foreach ($p in $saList) {
                    $trustee = "$($p.Trustee)".Trim()
                    if ($trustee -like "NT AUTHORITY\*" -or $trustee -like "S-1-5-*") { continue }
                    $matchedUser = $userLookup[$trustee.ToLower()]
                    if ($null -eq $matchedUser) {
                        $matchedUser = Resolve-ExternalTrustee -Trustee $trustee -Cache $externalCache
                    }
                    if ($null -ne $matchedUser -and $matchedUser.UserPrincipalName -ine $mb.UserPrincipalName) {
                        $uKey = $matchedUser.UserPrincipalName.ToLower()
                        if (-not $perUserMap.ContainsKey($uKey)) { $perUserMap[$uKey] = @{} }
                        if (-not $perUserMap[$uKey].ContainsKey($mbKey)) {
                            $perUserMap[$uKey][$mbKey] = @{ User = $matchedUser; Mailbox = $mb; FullAccess = $false; SendAs = $false; SendOnBehalf = $false }
                        }
                        $perUserMap[$uKey][$mbKey].SendAs = $true
                    }
                }
            } catch {
                Write-Verbose "SendAs index skipped for $mbIdentity"
            }

            # 3. SendOnBehalf
            if ($mb.GrantSendOnBehalfTo -and $mb.GrantSendOnBehalfTo.Count -gt 0) {
                foreach ($sob in $mb.GrantSendOnBehalfTo) {
                    $sobStr = "$sob".Trim()
                    $matchedUser = $userLookup[$sobStr.ToLower()]
                    if ($null -eq $matchedUser) {
                        $matchedUser = Resolve-ExternalTrustee -Trustee $sobStr -Cache $externalCache
                    }
                    if ($null -ne $matchedUser -and $matchedUser.UserPrincipalName -ine $mb.UserPrincipalName) {
                        $uKey = $matchedUser.UserPrincipalName.ToLower()
                        if (-not $perUserMap.ContainsKey($uKey)) { $perUserMap[$uKey] = @{} }
                        if (-not $perUserMap[$uKey].ContainsKey($mbKey)) {
                            $perUserMap[$uKey][$mbKey] = @{ User = $matchedUser; Mailbox = $mb; FullAccess = $false; SendAs = $false; SendOnBehalf = $false }
                        }
                        $perUserMap[$uKey][$mbKey].SendOnBehalf = $true
                    }
                }
            }
        }

        # Populate per-user cache and flat FullIndexResults (preserving external/non-mailbox trustees too)
        $allFlatRows = [System.Collections.Generic.List[MailboxAccessResultItem]]::new()

        foreach ($uKey in $perUserMap.Keys) {
            $cacheKey = "$uKey|incUser=$includeUserMailboxes"
            $userResults = [System.Collections.Generic.List[MailboxAccessResultItem]]::new()

            foreach ($entry in $perUserMap[$uKey].Values) {
                $targetMb = $entry.Mailbox
                $uObj     = $entry.User
                $permParts = [System.Collections.Generic.List[string]]::new()
                if ($entry.FullAccess)   { $permParts.Add("FullAccess") }
                if ($entry.SendAs)       { $permParts.Add("SendAs") }
                if ($entry.SendOnBehalf) { $permParts.Add("SendOnBehalf") }

                $ri = [MailboxAccessResultItem]::new()
                $ri.UserDisplayName    = $uObj.DisplayName
                $ri.UserPrincipalName  = $uObj.UserPrincipalName
                $ri.UserAccountStatus  = $uObj.AccountStatus
                $ri.UserType           = if ($uObj.MailboxCategory -eq "User") { "User Mailbox" } elseif ($uObj.MailboxCategory -eq "Shared") { "Shared Mailbox" } else { $uObj.MailboxCategory }
                $ri.MailboxDisplayName = if ($targetMb.DisplayName) { "$($targetMb.DisplayName)" } else { "$($targetMb.Name)" }
                $ri.MailboxEmail       = "$($targetMb.PrimarySmtpAddress)"
                $ri.MailboxUPN         = "$($targetMb.UserPrincipalName)"
                $ri.MailboxType        = if ($targetMb.RecipientTypeDetails -eq "SharedMailbox") { "Shared Mailbox" } else { "User Mailbox" }
                $ri.FullAccess         = if ($entry.FullAccess)   { "Yes" } else { "-" }
                $ri.SendAs             = if ($entry.SendAs)       { "Yes" } else { "-" }
                $ri.SendOnBehalf       = if ($entry.SendOnBehalf) { "Yes" } else { "-" }
                $ri.PermissionsSummary = ($permParts -join ", ")
                $ri.GALStatus          = if ([bool]$targetMb.HiddenFromAddressListsEnabled) { "Hidden" } else { "Visible" }
                $userResults.Add($ri)
                $allFlatRows.Add($ri)
            }

            $global:UserAccessCache[$cacheKey] = @($userResults | Sort-Object MailboxDisplayName)
        }

        # Also seed empty arrays for every loaded mailbox user so clicking 0-delegation users is instant
        foreach ($mb in $global:AllMailboxes) {
            $uKey = "$($mb.UserPrincipalName)".ToLower()
            $cacheKey = "$uKey|incUser=$includeUserMailboxes"
            if (-not $global:UserAccessCache.ContainsKey($cacheKey)) {
                $global:UserAccessCache[$cacheKey] = @()
            }
        }

        $global:FullIndexResults = @($allFlatRows | Sort-Object UserDisplayName, MailboxDisplayName)
        $global:IsFullIndexBuilt = $true
        Update-IndexBadge

        $totalElapsed = $sw.Elapsed.ToString("mm\:ss")
        Update-AppProgress 100 "Full scan complete in $totalElapsed ($($global:FullIndexResults.Count) delegation(s) across $($targetPool.Count) mailbox(es))."
        Write-AppLog "Indexed $($targetPool.Count) mailboxes in $totalElapsed. Found $($global:FullIndexResults.Count) total delegation(s)." "SUCCESS"
        return $true
    } finally {
        Set-BusyState $false
    }
}

function Invoke-FullTenantReview {
    if (-not (Connect-ExchangeService)) { return }

    if ($global:IsFullIndexBuilt) {
        $ans = [System.Windows.MessageBox]::Show(
            "A Full Tenant Review is already cached ($($global:FullIndexResults.Count) delegation(s)).`r`n`r`nClick Yes to display the cached results immediately, or No to re-scan Exchange Online.",
            "Cached Full Review Available",
            [System.Windows.MessageBoxButton]::YesNoCancel,
            [System.Windows.MessageBoxImage]::Question
        )
        if ($ans -eq [System.Windows.MessageBoxResult]::Cancel) { return }
        if ($ans -eq [System.Windows.MessageBoxResult]::No) {
            if (-not (Initialize-SharedMailboxIndex -SkipConfirmation)) { return }
        }
    } else {
        if (-not (Initialize-SharedMailboxIndex)) { return }
    }

    $distinctUsers = @($global:FullIndexResults | Select-Object -ExpandProperty UserPrincipalName -Unique).Count
    $subtitle = "All mailboxes scanned ($($global:SharedMailboxes.Count) Shared)  |  $distinctUsers distinct trustee(s) hold $($global:FullIndexResults.Count) delegation(s)"
    Show-AccessReviewResult -Title "Full Tenant Review" -Subtitle $subtitle -Results $global:FullIndexResults -ViewMode "FullReview" -ExportSlug "FullTenantReview"
}

function Invoke-DisabledAccountReview {
    if (-not (Connect-ExchangeService)) { return }

    if ($global:AllMailboxes.Count -eq 0) {
        Import-TenancyMailbox
    }

    if (-not $global:IsFullIndexBuilt) {
        Write-AppLog "Running Shared Mailbox index to audit all $($global:DisabledUsers.Count) disabled user mailbox(es) and any unlicensed disabled trustees..." "INFO"
        if (-not (Initialize-SharedMailboxIndex)) { return }
    }

    $disabledRows = @($global:FullIndexResults | Where-Object { $_.UserAccountStatus -eq 'Disabled' } | Sort-Object UserDisplayName, MailboxDisplayName)
    $distinctDisabledWithAccess = @($disabledRows | Select-Object -ExpandProperty UserPrincipalName -Unique).Count
    $subtitle = "Audited $($global:DisabledUsers.Count) disabled user mailbox(es)  |  $distinctDisabledWithAccess disabled account(s) hold $($disabledRows.Count) delegation(s)"

    Show-AccessReviewResult -Title "Disabled Accounts Review" -Subtitle $subtitle -Results $disabledRows -ViewMode "Disabled" -ExportSlug "DisabledAccounts"
    Write-AppLog "Disabled Accounts Review complete: $distinctDisabledWithAccess disabled account(s) hold $($disabledRows.Count) mailbox delegation(s)." "SUCCESS"
}

function Invoke-SelectedUserReview {
    $targets = @($global:UserCollection | Where-Object { $_.IsSelected })
    if ($targets.Count -eq 0 -and $null -ne $dgUsers) {
        $targets = @($dgUsers.SelectedItems | ForEach-Object { $_ -as [DirectoryUserItem] } | Where-Object { $null -ne $_ })
    }

    if ($targets.Count -eq 0) {
        Write-AppLog "Please select or tick at least one user from the left list first." "WARN"
        return
    }

    if ($targets.Count -eq 1) {
        Get-SingleUserMailboxAccess -SelectedUser $targets[0] -ForceRefresh $false
        return
    }

    if (-not (Connect-ExchangeService)) { return }

    if (-not $global:IsFullIndexBuilt) {
        Write-AppLog "Multi-user review ($($targets.Count) users): building shared mailbox index once for fast batch lookup..." "INFO"
        if (-not (Initialize-SharedMailboxIndex)) { return }
    }

    $includeUserMailboxes = ($null -ne $chkIncludeUserMailboxes -and [bool]$chkIncludeUserMailboxes.IsChecked)
    $combined = [System.Collections.Generic.List[MailboxAccessResultItem]]::new()

    foreach ($u in $targets) {
        $cacheKey = "$($u.UserPrincipalName.ToLower())|incUser=$includeUserMailboxes"
        if ($global:UserAccessCache.ContainsKey($cacheKey)) {
            foreach ($row in $global:UserAccessCache[$cacheKey]) {
                $combined.Add($row)
            }
        }
    }

    $sortedCombined = @($combined | Sort-Object UserDisplayName, MailboxDisplayName)
    $disabledCount  = @($targets | Where-Object { $_.IsDisabledUser }).Count
    $subtitle       = "Audited $($targets.Count) selected user(s) ($disabledCount disabled)  |  $($sortedCombined.Count) delegation(s) found"

    Show-AccessReviewResult -Title "Selected Users Review ($($targets.Count) users)" -Subtitle $subtitle -Results $sortedCombined -ViewMode "Selected" -ExportSlug "SelectedUsers"
    Write-AppLog "Selected Users Review complete: $($sortedCombined.Count) delegation(s) across $($targets.Count) user(s)." "SUCCESS"
}

# -------------------------------------------------------------------------
# UI Display & Filtering Helpers
# -------------------------------------------------------------------------
function Show-AccessReviewResult {
    param (
        [string]$Title,
        [string]$Subtitle,
        [MailboxAccessResultItem[]]$Results,
        [ValidateSet("Single", "Selected", "Disabled", "FullReview")]
        [string]$ViewMode = "Single",
        [string]$ExportSlug = "User"
    )

    $global:CurrentViewMode   = $ViewMode
    $global:CurrentExportSlug = $ExportSlug
    $global:AccessCollection.Clear()

    $faCount  = 0
    $saCount  = 0
    $sobCount = 0

    if ($null -ne $Results) {
        foreach ($r in $Results) {
            if ($r.FullAccess -eq "Yes")   { $faCount++ }
            if ($r.SendAs -eq "Yes")       { $saCount++ }
            if ($r.SendOnBehalf -eq "Yes") { $sobCount++ }
            $global:AccessCollection.Add($r)
        }
    }

    $colVis = if ($ViewMode -eq "Single") { [System.Windows.Visibility]::Collapsed } else { [System.Windows.Visibility]::Visible }
    if ($null -ne $colUserDisplayName) { $colUserDisplayName.Visibility = $colVis }
    if ($null -ne $colUserUpn)         { $colUserUpn.Visibility = $colVis }
    if ($null -ne $colUserStatus)      { $colUserStatus.Visibility = $colVis }
    if ($null -ne $lblStatTotalLabel)  { $lblStatTotalLabel.Text = if ($ViewMode -eq "Single") { "Mailboxes" } else { "Delegations" } }

    $lblSelectedUserName.Text  = $Title
    $lblSelectedUserEmail.Text = $Subtitle
    $lblStatTotal.Text         = "$(if ($null -ne $Results) { $Results.Count } else { 0 })"
    $lblStatFullAccess.Text    = "$faCount"
    $lblStatSendAs.Text        = "$saCount"
    $lblStatSendOnBehalf.Text  = "$sobCount"

    Set-AccessResultFilter
}

function Set-UserListFilter {
    $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($dgUsers.ItemsSource)
    if ($null -eq $view) { return }

    $search = if ($null -ne $txtUserSearch) { $txtUserSearch.Text.Trim() } else { "" }

    $view.Filter = [Predicate[object]]{
        param($item)
        $u = $item -as [DirectoryUserItem]
        if ($null -eq $u) { return $false }

        if (-not [string]::IsNullOrWhiteSpace($search)) {
            $matchName   = $u.DisplayName -and $u.DisplayName.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            $matchUPN    = $u.UserPrincipalName -and $u.UserPrincipalName.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            $matchEmail  = $u.PrimarySmtpAddress -and $u.PrimarySmtpAddress.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            $matchAlias  = $u.Alias -and $u.Alias.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            $matchStatus = $u.AccountStatus -and $u.AccountStatus.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            if (-not ($matchName -or $matchUPN -or $matchEmail -or $matchAlias -or $matchStatus)) { return $false }
        }
        return $true
    }

    $visibleCount = @($view).Count
    $checkedCount = @($global:UserCollection | Where-Object { $_.IsSelected }).Count
    if ($null -ne $lblUserCount) {
        $tickTag = if ($checkedCount -gt 0) { " ($checkedCount ticked)" } else { "" }
        $lblUserCount.Text = "$visibleCount of $($global:UserCollection.Count)$tickTag"
    }
}

function Set-AccessResultFilter {
    $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($dgAccessResults.ItemsSource)
    if ($null -eq $view) { return }

    $search      = if ($null -ne $txtResultSearch)  { $txtResultSearch.Text.Trim() }  else { "" }
    $permMode    = if ($null -ne $cmbPermFilter)    { $cmbPermFilter.SelectedIndex }   else { 0 }
    $accountMode = if ($null -ne $cmbAccountFilter) { $cmbAccountFilter.SelectedIndex } else { 0 }

    $view.Filter = [Predicate[object]]{
        param($item)
        $r = $item -as [MailboxAccessResultItem]
        if ($null -eq $r) { return $false }

        switch ($permMode) {
            1 { if ($r.FullAccess -ne "Yes")   { return $false } }
            2 { if ($r.SendAs -ne "Yes")       { return $false } }
            3 { if ($r.SendOnBehalf -ne "Yes") { return $false } }
        }

        switch ($accountMode) {
            1 { if ($r.UserAccountStatus -ne "Disabled") { return $false } }
            2 { if ($r.UserAccountStatus -ne "Enabled")  { return $false } }
            3 { if ($r.UserAccountStatus -in @("Enabled", "Disabled")) { return $false } }
        }

        if (-not [string]::IsNullOrWhiteSpace($search)) {
            $mUser   = $r.UserDisplayName -and $r.UserDisplayName.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            $mUpn    = $r.UserPrincipalName -and $r.UserPrincipalName.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            $mStatus = $r.UserAccountStatus -and $r.UserAccountStatus.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            $mName   = $r.MailboxDisplayName -and $r.MailboxDisplayName.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            $mMail   = $r.MailboxEmail -and $r.MailboxEmail.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            $mPerm   = $r.PermissionsSummary -and $r.PermissionsSummary.IndexOf($search, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
            if (-not ($mUser -or $mUpn -or $mStatus -or $mName -or $mMail -or $mPerm)) { return $false }
        }

        return $true
    }
}

# -------------------------------------------------------------------------
# CSV Export Functions
# -------------------------------------------------------------------------
function Export-CurrentViewReport {
    $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($dgAccessResults.ItemsSource)
    $visibleRows = @($view | ForEach-Object { $_ -as [MailboxAccessResultItem] } | Where-Object { $null -ne $_ })

    if ($visibleRows.Count -eq 0) {
        [System.Windows.MessageBox]::Show("There are no visible mailbox access results to export in the current view.", "Nothing to Export", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }

    $slug = if (-not [string]::IsNullOrWhiteSpace($global:CurrentExportSlug)) { $global:CurrentExportSlug } else { "Report" }
    $timestamp = (Get-Date).ToString("ddMMyy-HHmmss")

    $saveDlg = [System.Windows.Forms.SaveFileDialog]::new()
    $saveDlg.InitialDirectory = $global:ReportsDirectory
    $saveDlg.FileName = "SharedMailboxAccess-$slug-$timestamp.csv"
    $saveDlg.Filter = "CSV Files (*.csv)|*.csv|All Files (*.*)|*.*"

    if ($saveDlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            $visibleRows | Export-Csv -Path $saveDlg.FileName -NoTypeInformation -Encoding UTF8
            Write-AppLog "Exported $($visibleRows.Count) visible row(s) to $($saveDlg.FileName)" "SUCCESS"
            [System.Windows.MessageBox]::Show("Report exported successfully ($($visibleRows.Count) rows):`r`n$($saveDlg.FileName)", "Export Complete", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
        } catch {
            Write-AppLog "Failed to export CSV: $($_.Exception.Message)" "ERROR"
        }
    }
}

function Export-FullTenantReport {
    if (-not $global:IsFullIndexBuilt) {
        $ans = [System.Windows.MessageBox]::Show(
            "To export a full tenant report for all users and shared mailboxes, a Full Tenant Review scan is required first.`r`n`r`nWould you like to run the Full Tenant Review now?",
            "Full Scan Required",
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Question
        )
        if ($ans -eq [System.Windows.MessageBoxResult]::Yes) {
            if (-not (Initialize-SharedMailboxIndex -SkipConfirmation)) { return }
        } else {
            return
        }
    }

    if (-not $global:IsFullIndexBuilt) { return }

    if ($global:FullIndexResults.Count -eq 0) {
        [System.Windows.MessageBox]::Show("No shared mailbox delegations were found across the tenant.", "Empty Report", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }

    $timestamp = (Get-Date).ToString("ddMMyy-HHmmss")
    $saveDlg = [System.Windows.Forms.SaveFileDialog]::new()
    $saveDlg.InitialDirectory = $global:ReportsDirectory
    $saveDlg.FileName = "Tenant-SharedMailboxAccess-FullReview-$timestamp.csv"
    $saveDlg.Filter = "CSV Files (*.csv)|*.csv|All Files (*.*)|*.*"

    if ($saveDlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            $global:FullIndexResults | Sort-Object UserDisplayName, MailboxDisplayName | Export-Csv -Path $saveDlg.FileName -NoTypeInformation -Encoding UTF8
            Write-AppLog "Exported full tenant report ($($global:FullIndexResults.Count) delegation rows) to $($saveDlg.FileName)" "SUCCESS"
            [System.Windows.MessageBox]::Show("Full tenant report exported ($($global:FullIndexResults.Count) delegations):`r`n$($saveDlg.FileName)", "Export Complete", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
        } catch {
            Write-AppLog "Failed to export full tenant CSV: $($_.Exception.Message)" "ERROR"
        }
    }
}

# -------------------------------------------------------------------------
# WPF XAML User Interface (Dynamic System Dark/Light Theme)
# -------------------------------------------------------------------------
[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Microsoft 365 Shared Mailbox Access Viewer v2.0"
        Height="820" Width="1340" MinHeight="640" MinWidth="860"
        WindowStartupLocation="Manual" Background="#091122" Foreground="{DynamicResource BrushTextPrimary}" FontSize="12.5">
    <Window.Resources>
        <SolidColorBrush x:Key="BrushCanvas" Color="#091122"/>
        <SolidColorBrush x:Key="BrushChromeBar" Color="#CC070D19"/>
        <SolidColorBrush x:Key="BrushHairline" Color="#1CFFFFFF"/>
        <SolidColorBrush x:Key="BrushCardBg" Color="#B30D192E"/>
        <SolidColorBrush x:Key="BrushCardBorder" Color="#26354D"/>
        <SolidColorBrush x:Key="BrushInputBg" Color="#C7070D1A"/>
        <SolidColorBrush x:Key="BrushLogBg" Color="#E6050A14"/>
        <SolidColorBrush x:Key="BrushPopupBg" Color="#0D192E"/>
        <SolidColorBrush x:Key="BrushTextPrimary" Color="#F8FAFC"/>
        <SolidColorBrush x:Key="BrushTextSecondary" Color="#CBD5E1"/>
        <SolidColorBrush x:Key="BrushTextMuted" Color="#94A3B8"/>
        <SolidColorBrush x:Key="BrushAccent" Color="#2DD4BF"/>
        <SolidColorBrush x:Key="BrushAccentHover" Color="#5EEAD4"/>
        <SolidColorBrush x:Key="BrushAccentPressed" Color="#14B8A6"/>
        <SolidColorBrush x:Key="BrushAccentFg" Color="#042F2E"/>
        <SolidColorBrush x:Key="BrushAccentTint" Color="#242DD4BF"/>
        <SolidColorBrush x:Key="BrushAccentBorder" Color="#6B2DD4BF"/>
        <SolidColorBrush x:Key="BrushSecBtnBg" Color="#14FFFFFF"/>
        <SolidColorBrush x:Key="BrushSecBtnHover" Color="#24FFFFFF"/>
        <SolidColorBrush x:Key="BrushSecBtnPressed" Color="#0DFFFFFF"/>
        <SolidColorBrush x:Key="BrushScrollThumb" Color="#26354D"/>
        <SolidColorBrush x:Key="BrushScrollTrack" Color="#050A14"/>
        <SolidColorBrush x:Key="BrushDisabledBg" Color="#1A2B44"/>
        <SolidColorBrush x:Key="BrushOk" Color="#34D399"/>
        <SolidColorBrush x:Key="BrushOkTint" Color="#1F34D399"/>
        <SolidColorBrush x:Key="BrushWarn" Color="#FBBF24"/>
        <SolidColorBrush x:Key="BrushWarnTint" Color="#24FBBF24"/>
        <SolidColorBrush x:Key="BrushErr" Color="#F87171"/>
        <SolidColorBrush x:Key="BrushGridHeaderBg" Color="#0B1528"/>
        <SolidColorBrush x:Key="BrushGridRowBg" Color="#091122"/>
        <SolidColorBrush x:Key="BrushGridAltRowBg" Color="#0C172B"/>
        <SolidColorBrush x:Key="BrushGridSelectedBg" Color="#1E3A5F"/>
        <SolidColorBrush x:Key="BrushGridLine" Color="#1A2B44"/>
        <SolidColorBrush x:Key="BrushDangerBg" Color="#26EF4444"/>
        <SolidColorBrush x:Key="BrushDangerHover" Color="#3CEF4444"/>
        <SolidColorBrush x:Key="BrushDangerBorder" Color="#66EF4444"/>
        <SolidColorBrush x:Key="BrushDangerFg" Color="#FCA5A5"/>

        <!-- Secondary Button -->
        <Style TargetType="Button">
            <Setter Property="Background" Value="{DynamicResource BrushSecBtnBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextSecondary}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushCardBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="12,6"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="border" Background="{TemplateBinding Background}"
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="6" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="border" Property="Background" Value="{DynamicResource BrushSecBtnHover}"/>
                            </Trigger>
                            <Trigger Property="IsPressed" Value="True">
                                <Setter TargetName="border" Property="Background" Value="{DynamicResource BrushSecBtnPressed}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="border" Property="Opacity" Value="0.45"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- Primary CTA -->
        <Style x:Key="PrimaryButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
            <Setter Property="Background" Value="{DynamicResource BrushAccent}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushAccentFg}"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="FontWeight" Value="Bold"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="border" Background="{TemplateBinding Background}"
                                CornerRadius="6" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="border" Property="Background" Value="{DynamicResource BrushAccentHover}"/>
                            </Trigger>
                            <Trigger Property="IsPressed" Value="True">
                                <Setter TargetName="border" Property="Background" Value="{DynamicResource BrushAccentPressed}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="border" Property="Background" Value="{DynamicResource BrushDisabledBg}"/>
                                <Setter Property="Foreground" Value="{DynamicResource BrushTextMuted}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- Outline Accent Button -->
        <Style x:Key="AccentButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
            <Setter Property="Background" Value="{DynamicResource BrushAccentTint}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushAccent}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushAccentBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
        </Style>

        <!-- Danger Button -->
        <Style x:Key="DangerButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
            <Setter Property="Background" Value="{DynamicResource BrushDangerBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushDangerFg}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushDangerBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="border" Background="{TemplateBinding Background}"
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="6" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="border" Property="Background" Value="{DynamicResource BrushDangerHover}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="border" Property="Opacity" Value="0.4"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="SuccessButton" TargetType="Button" BasedOn="{StaticResource PrimaryButton}"/>

        <Style TargetType="TextBox">
            <Setter Property="Background" Value="{DynamicResource BrushInputBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushCardBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="8,5"/>
            <Setter Property="CaretBrush" Value="{DynamicResource BrushAccent}"/>
            <Setter Property="SelectionBrush" Value="{DynamicResource BrushAccent}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Border x:Name="Border" Background="{TemplateBinding Background}"
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="6">
                            <ScrollViewer x:Name="PART_ContentHost" Margin="0"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsFocused" Value="True">
                                <Setter TargetName="Border" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="CheckBox">
            <Setter Property="Foreground" Value="{DynamicResource BrushTextSecondary}"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="CheckBox">
                        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                            <Border x:Name="Box" Width="16" Height="16" CornerRadius="4"
                                    Background="{DynamicResource BrushInputBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1"
                                    Margin="0,0,7,0" VerticalAlignment="Center">
                                <Path x:Name="CheckMark" Data="M 3,7.5 L 6.2,10.5 L 11.5,4"
                                      Stroke="{DynamicResource BrushAccentFg}" StrokeThickness="2" Visibility="Collapsed"
                                      StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round"/>
                            </Border>
                            <ContentPresenter VerticalAlignment="Center"/>
                        </StackPanel>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource BrushAccent}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/>
                                <Setter TargetName="CheckMark" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- ComboBox & ComboBoxItem -->
        <Style TargetType="ComboBoxItem">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextSecondary}"/>
            <Setter Property="Padding" Value="10,7"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBoxItem">
                        <Border x:Name="ItemBorder" Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}">
                            <ContentPresenter/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsHighlighted" Value="True">
                                <Setter TargetName="ItemBorder" Property="Background" Value="{DynamicResource BrushGridSelectedBg}"/>
                                <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
                            </Trigger>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="ItemBorder" Property="Background" Value="{DynamicResource BrushAccentTint}"/>
                                <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="ComboBox">
            <Setter Property="Background" Value="{DynamicResource BrushInputBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushCardBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="10,5"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBox">
                        <Grid>
                            <ToggleButton x:Name="ToggleButton" Focusable="False"
                                          IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"
                                          ClickMode="Press">
                                <ToggleButton.Template>
                                    <ControlTemplate TargetType="ToggleButton">
                                        <Border x:Name="ComboBorder" Background="{DynamicResource BrushInputBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6">
                                            <Grid>
                                                <Grid.ColumnDefinitions>
                                                    <ColumnDefinition Width="*"/>
                                                    <ColumnDefinition Width="26"/>
                                                </Grid.ColumnDefinitions>
                                                <Path Grid.Column="1" Data="M 0,0 L 4,4 L 8,0 Z" Fill="{DynamicResource BrushTextMuted}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                                            </Grid>
                                        </Border>
                                        <ControlTemplate.Triggers>
                                            <Trigger Property="IsMouseOver" Value="True">
                                                <Setter TargetName="ComboBorder" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/>
                                            </Trigger>
                                        </ControlTemplate.Triggers>
                                    </ControlTemplate>
                                </ToggleButton.Template>
                            </ToggleButton>
                            <ContentPresenter x:Name="ContentSite" IsHitTestVisible="False"
                                              Content="{TemplateBinding SelectionBoxItem}"
                                              ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"
                                              Margin="10,4,28,4" VerticalAlignment="Center" HorizontalAlignment="Left"/>
                            <Popup x:Name="Popup" Placement="Bottom" IsOpen="{TemplateBinding IsDropDownOpen}" AllowsTransparency="True" Focusable="False" PopupAnimation="Slide">
                                <Grid MinWidth="{TemplateBinding ActualWidth}" MaxHeight="260" SnapsToDevicePixels="True">
                                    <Border Background="{DynamicResource BrushPopupBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Margin="0,2,0,0">
                                        <ScrollViewer VerticalScrollBarVisibility="Auto">
                                            <StackPanel IsItemsHost="True" KeyboardNavigation.DirectionalNavigation="Contained"/>
                                        </ScrollViewer>
                                    </Border>
                                </Grid>
                            </Popup>
                        </Grid>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <!-- DataGrid -->
        <Style TargetType="DataGrid">
            <Setter Property="Background" Value="{DynamicResource BrushGridRowBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextSecondary}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushCardBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="RowBackground" Value="{DynamicResource BrushGridRowBg}"/>
            <Setter Property="AlternatingRowBackground" Value="{DynamicResource BrushGridAltRowBg}"/>
            <Setter Property="GridLinesVisibility" Value="Horizontal"/>
            <Setter Property="HorizontalGridLinesBrush" Value="{DynamicResource BrushGridLine}"/>
            <Setter Property="HeadersVisibility" Value="Column"/>
            <Setter Property="RowHeaderWidth" Value="0"/>
        </Style>

        <Style TargetType="DataGridColumnHeader">
            <Setter Property="Background" Value="{DynamicResource BrushGridHeaderBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextMuted}"/>
            <Setter Property="Padding" Value="10,7"/>
            <Setter Property="FontWeight" Value="Bold"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushCardBorder}"/>
            <Setter Property="BorderThickness" Value="0,0,0,1"/>
        </Style>

        <Style TargetType="DataGridRow">
            <Setter Property="Background" Value="{DynamicResource BrushGridRowBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextSecondary}"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{DynamicResource BrushAccentTint}"/>
                </Trigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{DynamicResource BrushGridSelectedBg}"/>
                    <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style TargetType="DataGridCell">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Padding" Value="8,4"/>
            <Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=DataGridRow}}"/>
            <Style.Triggers>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="Transparent"/>
                    <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style TargetType="ScrollBar">
            <Setter Property="Background" Value="{DynamicResource BrushScrollTrack}"/>
            <Setter Property="Width" Value="10"/>
            <Setter Property="MinWidth" Value="10"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ScrollBar">
                        <Grid Background="{TemplateBinding Background}">
                            <Track x:Name="PART_Track" IsDirectionReversed="True">
                                <Track.Thumb>
                                    <Thumb>
                                        <Thumb.Template>
                                            <ControlTemplate TargetType="Thumb">
                                                <Border Background="{DynamicResource BrushScrollThumb}" CornerRadius="4" Margin="2"/>
                                            </ControlTemplate>
                                        </Thumb.Template>
                                    </Thumb>
                                </Track.Thumb>
                            </Track>
                        </Grid>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="TabControl">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Padding" Value="0"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabControl">
                        <Grid>
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                            </Grid.RowDefinitions>
                            <Border Grid.Row="0" Background="{DynamicResource BrushChromeBar}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1,1,1,1" CornerRadius="6,6,0,0">
                                <TabPanel IsItemsHost="True" Margin="6,0"/>
                            </Border>
                            <ContentPresenter Grid.Row="1" ContentSource="SelectedContent"/>
                        </Grid>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="TabItem">
            <Setter Property="Foreground" Value="{DynamicResource BrushTextMuted}"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="FontSize" Value="12.5"/>
            <Setter Property="Padding" Value="14,8"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabItem">
                        <Border x:Name="TabBorder" Background="Transparent" BorderBrush="Transparent" BorderThickness="0,0,0,2" Padding="{TemplateBinding Padding}">
                            <ContentPresenter ContentSource="Header" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter Property="Foreground" Value="{DynamicResource BrushTextSecondary}"/>
                            </Trigger>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
                                <Setter TargetName="TabBorder" Property="Background" Value="{DynamicResource BrushAccentTint}"/>
                                <Setter TargetName="TabBorder" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>

    <Grid>
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <!-- TOP HEADER BAR -->
        <Border Grid.Row="0" Background="{DynamicResource BrushChromeBar}" BorderBrush="{DynamicResource BrushHairline}" BorderThickness="0,0,0,1" Padding="20,13">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>

                <StackPanel Orientation="Vertical" VerticalAlignment="Center">
                    <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                        <TextBlock Text="Shared Mailbox Access Viewer" Foreground="{DynamicResource BrushTextPrimary}" FontSize="18" FontWeight="Bold"/>
                        <Border Margin="10,0,0,0" Background="{DynamicResource BrushAccentTint}" BorderBrush="{DynamicResource BrushAccentBorder}" BorderThickness="1" CornerRadius="4" Padding="8,2" VerticalAlignment="Center">
                            <TextBlock Text="v2.0" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource BrushAccent}"/>
                        </Border>
                    </StackPanel>
                    <TextBlock Text="Audit Exchange Online Shared Mailbox Full Access, Send As, and Send on Behalf delegations across users, disabled accounts, or the full tenant."
                               Foreground="{DynamicResource BrushTextMuted}" FontSize="12" Margin="0,2,0,0" TextTrimming="CharacterEllipsis"/>
                </StackPanel>

                <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
                    <Button x:Name="BtnThemeToggle" Height="34" Margin="0,0,8,0" Padding="11,6" ToolTip="Follows Windows system light/dark theme automatically; click to toggle.">
                        <TextBlock x:Name="TxtThemeLabel" Text="Theme: System (Dark)"/>
                    </Button>
                    <Border x:Name="bdgConnection" Background="{DynamicResource BrushSecBtnBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="11,6" Margin="0,0,8,0" VerticalAlignment="Center">
                        <TextBlock x:Name="lblConnectionStatus" Text="Not Signed In" Foreground="{DynamicResource BrushTextMuted}" FontSize="12" FontWeight="SemiBold"/>
                    </Border>
                    <Button x:Name="btnConnect" Content="Sign In to Exchange Online" Style="{StaticResource PrimaryButton}" Height="34" Margin="0,0,8,0"/>
                    <Button x:Name="btnReloadMailboxes" Content="Reload" Height="34" Margin="0,0,8,0" ToolTip="Reload users and shared mailboxes from Exchange Online"/>
                    <Button x:Name="btnFullReview" Content="Full Tenant Review" Style="{StaticResource AccentButton}" Height="34" ToolTip="Scan all Shared Mailboxes for every user, disabled account, and external trustee"/>
                </StackPanel>
            </Grid>
        </Border>

        <!-- MAIN SPLIT CONTENT -->
        <Grid Grid.Row="1" Margin="16,12,16,10">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="440" MinWidth="340"/>
                <ColumnDefinition Width="12"/>
                <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>

            <!-- LEFT PANE: USER DIRECTORY LIST -->
            <Border Grid.Column="0" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Padding="12">
                <Grid>
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                        <RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>

                    <!-- Section Title -->
                    <Grid Grid.Row="0" Margin="0,0,0,8">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="Auto"/>
                        </Grid.ColumnDefinitions>
                        <TextBlock Text="1. Select Users" FontSize="14.5" FontWeight="Bold" Foreground="{DynamicResource BrushTextPrimary}"/>
                        <TextBlock x:Name="lblUserCount" Grid.Column="1" Text="0 of 0" FontSize="12" FontWeight="SemiBold" Foreground="{DynamicResource BrushAccent}" VerticalAlignment="Center"/>
                    </Grid>

                    <!-- Search Box -->
                    <Grid Grid.Row="1" Margin="0,0,0,8">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="Auto"/>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="Auto"/>
                        </Grid.ColumnDefinitions>
                        <TextBlock Text="Search:" VerticalAlignment="Center" Foreground="{DynamicResource BrushTextMuted}" FontWeight="SemiBold" Margin="0,0,8,0" FontSize="12"/>
                        <TextBox x:Name="txtUserSearch" Grid.Column="1" Height="30" VerticalContentAlignment="Center"
                                 ToolTip="Type a user's name, email, alias, or status (e.g. Disabled) to filter"/>
                        <Button x:Name="btnClearUserSearch" Grid.Column="2" Content="X" Width="30" Height="30" Padding="0" Margin="6,0,0,0" ToolTip="Clear search"/>
                    </Grid>

                    <!-- Account / Mailbox Filter -->
                    <Grid Grid.Row="2" Margin="0,0,0,8">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="Auto"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>
                        <TextBlock Text="Show:" VerticalAlignment="Center" Foreground="{DynamicResource BrushTextMuted}" FontWeight="SemiBold" Margin="0,0,10,0" FontSize="12"/>
                        <ComboBox x:Name="cmbUserFilter" Grid.Column="1" Height="30" SelectedIndex="0" VerticalContentAlignment="Center">
                            <ComboBoxItem Content="All User Mailboxes (Enabled &amp; Disabled)"/>
                            <ComboBoxItem Content="Disabled User Accounts Only"/>
                            <ComboBoxItem Content="Enabled User Accounts Only"/>
                            <ComboBoxItem Content="All Mailboxes (Users + Shared Mailboxes)"/>
                        </ComboBox>
                    </Grid>

                    <!-- Quick Selection Toolbar -->
                    <StackPanel Grid.Row="3" Orientation="Horizontal" Margin="0,0,0,8">
                        <Button x:Name="btnSelectFiltered" Content="Select Filtered" Height="26" Padding="9,2" FontSize="11" Margin="0,0,6,0" ToolTip="Tick all currently visible users in the filtered list"/>
                        <Button x:Name="btnSelectDisabled" Content="Select Disabled" Height="26" Padding="9,2" FontSize="11" Margin="0,0,6,0" ToolTip="Tick all disabled user accounts"/>
                        <Button x:Name="btnClearSelection" Content="Clear Ticks" Height="26" Padding="9,2" FontSize="11" ToolTip="Clear all ticked checkboxes"/>
                    </StackPanel>

                    <!-- Users DataGrid (Multi-Select + Checkboxes) -->
                    <DataGrid x:Name="dgUsers" Grid.Row="4" AutoGenerateColumns="False" CanUserAddRows="False"
                              SelectionMode="Extended" IsReadOnly="True" RowHeight="30" FontSize="12">
                        <DataGrid.Columns>
                            <DataGridTemplateColumn Header="Sel" Width="36">
                                <DataGridTemplateColumn.CellTemplate>
                                    <DataTemplate>
                                        <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}"
                                                  HorizontalAlignment="Center" VerticalAlignment="Center"/>
                                    </DataTemplate>
                                </DataGridTemplateColumn.CellTemplate>
                            </DataGridTemplateColumn>
                            <DataGridTextColumn Header="Display Name" Binding="{Binding DisplayName}" Width="1.2*"/>
                            <DataGridTextColumn Header="Email / UPN" Binding="{Binding PrimarySmtpAddress}" Width="1.4*"/>
                            <DataGridTextColumn Header="Status" Binding="{Binding AccountStatus}" Width="68"/>
                        </DataGrid.Columns>
                    </DataGrid>

                    <!-- Bottom Left Action Buttons -->
                    <StackPanel Grid.Row="5" Margin="0,10,0,0">
                        <Grid>
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="Auto"/>
                            </Grid.ColumnDefinitions>
                            <Button x:Name="btnCheckUser" Grid.Column="0" Content="Check Selected User" Style="{StaticResource PrimaryButton}" Height="34"/>
                            <Button x:Name="btnCancel" Grid.Column="1" Content="Stop" Style="{StaticResource DangerButton}" Height="34" MinWidth="72" Margin="8,0,0,0" IsEnabled="False"/>
                        </Grid>
                        <Button x:Name="btnReviewDisabled" Content="Review All Disabled Accounts" Style="{StaticResource AccentButton}" Height="32" Margin="0,7,0,0"
                                ToolTip="Audit all disabled user mailboxes and unlicensed disabled trustees holding shared mailbox access"/>
                    </StackPanel>
                </Grid>
            </Border>

            <!-- SPLITTER -->
            <GridSplitter Grid.Column="1" Width="12" HorizontalAlignment="Stretch" Background="Transparent"/>

            <!-- RIGHT PANE: MAILBOX ACCESS REVIEW -->
            <Grid Grid.Column="2">
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="*"/>
                </Grid.RowDefinitions>

                <!-- User Summary & KPI Strip (Flat container -> single-level KPI tiles) -->
                <Grid Grid.Row="0" Margin="0,0,0,10">
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="Auto"/>
                    </Grid.ColumnDefinitions>

                    <StackPanel VerticalAlignment="Center" Margin="0,0,12,0">
                        <StackPanel Orientation="Horizontal" Margin="0,0,0,4">
                            <TextBlock x:Name="lblSelectedUserName" Text="No User Selected" FontSize="17" FontWeight="Bold" Foreground="{DynamicResource BrushTextPrimary}"/>
                            <Border x:Name="bdgIndexStatus" Background="{DynamicResource BrushSecBtnBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="10,0,0,0" VerticalAlignment="Center">
                                <TextBlock x:Name="lblIndexStatus" Text="On-Demand Mode (Select user or run Review)" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextMuted}"/>
                            </Border>
                        </StackPanel>
                        <TextBlock x:Name="lblSelectedUserEmail" Text="Sign in, then check a single user, tick multiple users, review disabled accounts, or run a Full Tenant Review." FontSize="12" Foreground="{DynamicResource BrushTextMuted}" TextTrimming="CharacterEllipsis"/>
                    </StackPanel>

                    <!-- KPI Counters -->
                    <StackPanel Grid.Column="1" Orientation="Horizontal">
                        <Border Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="12,7" Margin="0,0,6,0" MinWidth="84">
                            <StackPanel HorizontalAlignment="Center">
                                <TextBlock x:Name="lblStatTotal" Text="0" FontSize="18" FontWeight="Bold" Foreground="{DynamicResource BrushAccent}" FontFamily="Cascadia Mono, Consolas" HorizontalAlignment="Center"/>
                                <TextBlock x:Name="lblStatTotalLabel" Text="Mailboxes" FontSize="10.5" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextMuted}" HorizontalAlignment="Center"/>
                            </StackPanel>
                        </Border>
                        <Border Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="12,7" Margin="0,0,6,0" MinWidth="84">
                            <StackPanel HorizontalAlignment="Center">
                                <TextBlock x:Name="lblStatFullAccess" Text="0" FontSize="18" FontWeight="Bold" Foreground="{DynamicResource BrushOk}" FontFamily="Cascadia Mono, Consolas" HorizontalAlignment="Center"/>
                                <TextBlock Text="Full Access" FontSize="10.5" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextMuted}" HorizontalAlignment="Center"/>
                            </StackPanel>
                        </Border>
                        <Border Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="12,7" Margin="0,0,6,0" MinWidth="84">
                            <StackPanel HorizontalAlignment="Center">
                                <TextBlock x:Name="lblStatSendAs" Text="0" FontSize="18" FontWeight="Bold" Foreground="{DynamicResource BrushWarn}" FontFamily="Cascadia Mono, Consolas" HorizontalAlignment="Center"/>
                                <TextBlock Text="Send As" FontSize="10.5" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextMuted}" HorizontalAlignment="Center"/>
                            </StackPanel>
                        </Border>
                        <Border Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="12,7" MinWidth="92">
                            <StackPanel HorizontalAlignment="Center">
                                <TextBlock x:Name="lblStatSendOnBehalf" Text="0" FontSize="18" FontWeight="Bold" Foreground="{DynamicResource BrushTextSecondary}" FontFamily="Cascadia Mono, Consolas" HorizontalAlignment="Center"/>
                                <TextBlock Text="Send On Behalf" FontSize="10.5" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextMuted}" HorizontalAlignment="Center"/>
                            </StackPanel>
                        </Border>
                    </StackPanel>
                </Grid>

                <!-- Tabbed Results & Activity Log -->
                <TabControl Grid.Row="1">
                    <TabItem Header="Permissions Grid">
                        <Grid Margin="0,8,0,0">
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                            </Grid.RowDefinitions>

                            <!-- Filter Bar -->
                            <Border Grid.Row="0" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="10,7" Margin="0,0,0,8">
                                <WrapPanel Orientation="Horizontal" VerticalAlignment="Center">
                                    <StackPanel Orientation="Horizontal" VerticalAlignment="Center" Margin="0,2,12,2">
                                        <TextBlock Text="Filter:" VerticalAlignment="Center" Foreground="{DynamicResource BrushTextMuted}" FontWeight="SemiBold" Margin="0,0,6,0" FontSize="12"/>
                                        <TextBox x:Name="txtResultSearch" Width="155" Height="30" VerticalContentAlignment="Center"
                                                 ToolTip="Filter by user, mailbox name, email, or permission"/>
                                    </StackPanel>

                                    <StackPanel Orientation="Horizontal" VerticalAlignment="Center" Margin="0,2,12,2">
                                        <TextBlock Text="Permission:" VerticalAlignment="Center" Foreground="{DynamicResource BrushTextMuted}" FontWeight="SemiBold" Margin="0,0,6,0" FontSize="12"/>
                                        <ComboBox x:Name="cmbPermFilter" Width="150" Height="30" SelectedIndex="0" VerticalContentAlignment="Center">
                                            <ComboBoxItem Content="All Permissions"/>
                                            <ComboBoxItem Content="Full Access Only"/>
                                            <ComboBoxItem Content="Send As Only"/>
                                            <ComboBoxItem Content="Send On Behalf Only"/>
                                        </ComboBox>
                                    </StackPanel>

                                    <StackPanel Orientation="Horizontal" VerticalAlignment="Center" Margin="0,2,12,2">
                                        <TextBlock Text="Account:" VerticalAlignment="Center" Foreground="{DynamicResource BrushTextMuted}" FontWeight="SemiBold" Margin="0,0,6,0" FontSize="12"/>
                                        <ComboBox x:Name="cmbAccountFilter" Width="150" Height="30" SelectedIndex="0" VerticalContentAlignment="Center">
                                            <ComboBoxItem Content="All Accounts"/>
                                            <ComboBoxItem Content="Disabled Only"/>
                                            <ComboBoxItem Content="Enabled Only"/>
                                            <ComboBoxItem Content="Non-Mailbox / Groups"/>
                                        </ComboBox>
                                    </StackPanel>

                                    <CheckBox x:Name="chkIncludeUserMailboxes" VerticalAlignment="Center" Margin="0,2,0,2"
                                              ToolTip="Also check if users have delegated access to other regular User Mailboxes">
                                        <TextBlock Text="Include Delegated User Mailboxes" FontSize="12" Foreground="{DynamicResource BrushTextSecondary}" FontWeight="SemiBold"/>
                                    </CheckBox>
                                </WrapPanel>
                            </Border>

                            <!-- Results DataGrid -->
                            <DataGrid x:Name="dgAccessResults" Grid.Row="1" AutoGenerateColumns="False" CanUserAddRows="False"
                                      IsReadOnly="True" RowHeight="32" FontSize="12">
                                <DataGrid.Columns>
                                    <DataGridTextColumn x:Name="colUserDisplayName" Header="User" Binding="{Binding UserDisplayName}" Width="1.2*" Visibility="Collapsed"/>
                                    <DataGridTextColumn x:Name="colUserUpn" Header="User Email / UPN" Binding="{Binding UserPrincipalName}" Width="1.4*" Visibility="Collapsed"/>
                                    <DataGridTextColumn x:Name="colUserStatus" Header="Account Status" Binding="{Binding UserAccountStatus}" Width="95" Visibility="Collapsed"/>
                                    <DataGridTextColumn Header="Shared Mailbox Name" Binding="{Binding MailboxDisplayName}" Width="1.5*"/>
                                    <DataGridTextColumn Header="Mailbox Email" Binding="{Binding MailboxEmail}" Width="1.6*"/>
                                    <DataGridTextColumn Header="Type" Binding="{Binding MailboxType}" Width="110"/>
                                    <DataGridTextColumn Header="Full Access" Binding="{Binding FullAccess}" Width="80"/>
                                    <DataGridTextColumn Header="Send As" Binding="{Binding SendAs}" Width="75"/>
                                    <DataGridTextColumn Header="Send On Behalf" Binding="{Binding SendOnBehalf}" Width="100"/>
                                    <DataGridTextColumn Header="Permissions Summary" Binding="{Binding PermissionsSummary}" Width="1.3*"/>
                                    <DataGridTextColumn Header="GAL Status" Binding="{Binding GALStatus}" Width="80"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </Grid>
                    </TabItem>

                    <TabItem Header="Activity Log">
                        <Border Margin="0,8,0,0" Background="{DynamicResource BrushLogBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="10">
                            <TextBox x:Name="txtLog" Background="Transparent" Foreground="{DynamicResource BrushTextSecondary}" BorderThickness="0" Padding="0"
                                     FontFamily="Cascadia Mono, Consolas" FontSize="11.5" IsReadOnly="True" VerticalScrollBarVisibility="Auto" TextWrapping="Wrap"/>
                        </Border>
                    </TabItem>
                </TabControl>
            </Grid>
        </Grid>

        <!-- SLIM PROGRESS BAR -->
        <ProgressBar x:Name="progressBar" Grid.Row="2" Height="3" Minimum="0" Maximum="100" Value="0"
                     Background="{DynamicResource BrushGridHeaderBg}" Foreground="{DynamicResource BrushAccent}" BorderThickness="0"/>

        <!-- SINGLE-ROW FOOTER -->
        <Border Grid.Row="3" Background="{DynamicResource BrushChromeBar}" BorderBrush="{DynamicResource BrushHairline}" BorderThickness="0,1,0,0" Padding="20,10">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>

                <TextBlock x:Name="lblProgress" Grid.Column="0" Text="Ready. Click 'Sign In to Exchange Online' to load users."
                           Foreground="{DynamicResource BrushTextMuted}" FontSize="12" FontWeight="SemiBold" VerticalAlignment="Center"
                           TextTrimming="CharacterEllipsis" Margin="0,0,16,0"/>

                <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
                    <Button x:Name="btnExportUserCsv" Content="Export Current View CSV" Height="34" Margin="0,0,10,0"/>
                    <Button x:Name="btnExportAllCsv" Content="Export Full Tenant CSV" Style="{StaticResource SuccessButton}" Height="34"/>
                </StackPanel>
            </Grid>
        </Border>
    </Grid>
</Window>
"@

# -------------------------------------------------------------------------
# Initialize WPF Window & Bind Controls
# -------------------------------------------------------------------------
$reader = [System.Xml.XmlNodeReader]::new($xaml)
$window = [System.Windows.Markup.XamlReader]::Load($reader)
Initialize-StandardGuiWindow -Window $window

$btnThemeToggle         = $window.FindName("BtnThemeToggle")
$txtThemeLabel          = $window.FindName("TxtThemeLabel")
$bdgConnection          = $window.FindName("bdgConnection")
$lblConnectionStatus    = $window.FindName("lblConnectionStatus")
$btnConnect             = $window.FindName("btnConnect")
$btnReloadMailboxes     = $window.FindName("btnReloadMailboxes")
$btnFullReview          = $window.FindName("btnFullReview")

$lblUserCount           = $window.FindName("lblUserCount")
$txtUserSearch          = $window.FindName("txtUserSearch")
$btnClearUserSearch     = $window.FindName("btnClearUserSearch")
$cmbUserFilter          = $window.FindName("cmbUserFilter")
$btnSelectFiltered      = $window.FindName("btnSelectFiltered")
$btnSelectDisabled      = $window.FindName("btnSelectDisabled")
$btnClearSelection      = $window.FindName("btnClearSelection")
$dgUsers                = $window.FindName("dgUsers")
$btnCheckUser           = $window.FindName("btnCheckUser")
$btnCancel              = $window.FindName("btnCancel")
$btnReviewDisabled      = $window.FindName("btnReviewDisabled")

$lblSelectedUserName    = $window.FindName("lblSelectedUserName")
$lblSelectedUserEmail   = $window.FindName("lblSelectedUserEmail")
$bdgIndexStatus         = $window.FindName("bdgIndexStatus")
$lblIndexStatus         = $window.FindName("lblIndexStatus")
$lblStatTotal           = $window.FindName("lblStatTotal")
$lblStatTotalLabel      = $window.FindName("lblStatTotalLabel")
$lblStatFullAccess      = $window.FindName("lblStatFullAccess")
$lblStatSendAs          = $window.FindName("lblStatSendAs")
$lblStatSendOnBehalf    = $window.FindName("lblStatSendOnBehalf")

$txtResultSearch        = $window.FindName("txtResultSearch")
$cmbPermFilter          = $window.FindName("cmbPermFilter")
$cmbAccountFilter       = $window.FindName("cmbAccountFilter")
$chkIncludeUserMailboxes= $window.FindName("chkIncludeUserMailboxes")
$btnExportUserCsv       = $window.FindName("btnExportUserCsv")
$btnExportAllCsv        = $window.FindName("btnExportAllCsv")
$dgAccessResults        = $window.FindName("dgAccessResults")
$colUserDisplayName     = $window.FindName("colUserDisplayName")
$colUserUpn             = $window.FindName("colUserUpn")
$colUserStatus          = $window.FindName("colUserStatus")

$lblProgress            = $window.FindName("lblProgress")
$progressBar            = $window.FindName("progressBar")
$txtLog                 = $window.FindName("txtLog")

# Theme State + Painted Win11 Chrome Hook
$global:IsDarkTheme = Get-SystemIsDarkTheme
$global:IsSystemThemeAuto = $true
Set-StandardGuiTheme -Window $window -IsDark $global:IsDarkTheme -ThemeLabel $txtThemeLabel -IsSystemAuto $true

$window.Add_SourceInitialized({
    Set-StandardGuiTheme -Window $window -IsDark $global:IsDarkTheme -ThemeLabel $txtThemeLabel -IsSystemAuto $global:IsSystemThemeAuto
})

$userPrefHandler = [Microsoft.Win32.UserPreferenceChangedEventHandler]{
    param($sender, $e)
    if ($e.Category -eq [Microsoft.Win32.UserPreferenceCategory]::General -and $global:IsSystemThemeAuto) {
        $window.Dispatcher.Invoke([Action]{
            $global:IsDarkTheme = Get-SystemIsDarkTheme
            Set-StandardGuiTheme -Window $window -IsDark $global:IsDarkTheme -ThemeLabel $txtThemeLabel -IsSystemAuto $true
        })
    }
}
[Microsoft.Win32.SystemEvents]::add_UserPreferenceChanged($userPrefHandler)
$window.Add_Closed({
    try { [Microsoft.Win32.SystemEvents]::remove_UserPreferenceChanged($userPrefHandler) } catch {}
})

if ($btnThemeToggle) {
    $btnThemeToggle.Add_Click({
        $global:IsSystemThemeAuto = $false
        $global:IsDarkTheme = -not $global:IsDarkTheme
        Set-StandardGuiTheme -Window $window -IsDark $global:IsDarkTheme -ThemeLabel $txtThemeLabel -IsSystemAuto $false
    })
}

# Bind ObservableCollections
$dgUsers.ItemsSource         = $global:UserCollection
$dgAccessResults.ItemsSource = $global:AccessCollection

# -------------------------------------------------------------------------
# Wire Event Handlers
# -------------------------------------------------------------------------
$btnConnect.Add_Click({
    $isAlreadyConn = ($btnConnect.Content -like "*Reconnect*")
    Import-TenancyMailbox -ForceNewSignIn:$isAlreadyConn
})

$btnReloadMailboxes.Add_Click({
    Import-TenancyMailbox
})

$btnFullReview.Add_Click({
    Invoke-FullTenantReview
})

$btnReviewDisabled.Add_Click({
    Invoke-DisabledAccountReview
})

$btnCheckUser.Add_Click({
    $checked = @($global:UserCollection | Where-Object { $_.IsSelected })
    if ($checked.Count -eq 0 -and @($dgUsers.SelectedItems).Count -eq 1) {
        $sel = $dgUsers.SelectedItem -as [DirectoryUserItem]
        Get-SingleUserMailboxAccess -SelectedUser $sel -ForceRefresh $true
    } else {
        Invoke-SelectedUserReview
    }
})

$btnSelectFiltered.Add_Click({
    $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($dgUsers.ItemsSource)
    foreach ($item in $view) {
        $u = $item -as [DirectoryUserItem]
        if ($null -ne $u) { $u.IsSelected = $true }
    }
    $dgUsers.Items.Refresh()
    Update-SelectionActionLabel
})

$btnSelectDisabled.Add_Click({
    $count = 0
    foreach ($u in $global:UserCollection) {
        if ($u.IsDisabledUser) {
            $u.IsSelected = $true
            $count++
        }
    }
    $dgUsers.Items.Refresh()
    Update-SelectionActionLabel
    if ($count -eq 0 -and $global:DisabledUsers.Count -gt 0) {
        Write-AppLog "Disabled users exist ($($global:DisabledUsers.Count)), but current Show filter hides them. Switch Show to 'All User Mailboxes' or 'Disabled User Accounts Only'." "INFO"
    }
})

$btnClearSelection.Add_Click({
    foreach ($u in $global:UserCollection) {
        $u.IsSelected = $false
    }
    $dgUsers.Items.Refresh()
    Update-SelectionActionLabel
})

$dgUsers.AddHandler(
    [System.Windows.Controls.Primitives.ButtonBase]::ClickEvent,
    [System.Windows.RoutedEventHandler]{
        param($sender, $e)
        if ($e.OriginalSource -is [System.Windows.Controls.CheckBox]) {
            Update-SelectionActionLabel
        }
    }
)

$btnCancel.Add_Click({
    $global:CancelRequested = $true
    Write-AppLog "Cancellation requested..." "WARN"
})

$txtUserSearch.Add_TextChanged({
    Set-UserListFilter
})

$btnClearUserSearch.Add_Click({
    $txtUserSearch.Text = ""
})

$cmbUserFilter.Add_SelectionChanged({
    if ($global:AllMailboxes.Count -gt 0) {
        Set-UserListGrid
    }
})

# When selection changes in the left DataGrid:
# - Update multi-select button label
# - If a single user is selected and cached/indexed, display immediately (0ms)
$dgUsers.Add_SelectionChanged({
    Update-SelectionActionLabel

    $selectedItems = @($dgUsers.SelectedItems | ForEach-Object { $_ -as [DirectoryUserItem] } | Where-Object { $null -ne $_ })
    if ($selectedItems.Count -ne 1) { return }

    $sel = $selectedItems[0]
    $includeUserMailboxes = [bool]$chkIncludeUserMailboxes.IsChecked
    $cacheKey = "$($sel.UserPrincipalName.ToLower())|incUser=$includeUserMailboxes"

    if ($global:IsFullIndexBuilt -or $global:UserAccessCache.ContainsKey($cacheKey)) {
        Get-SingleUserMailboxAccess -SelectedUser $sel -ForceRefresh $false
    } else {
        Show-AccessReviewResult -Title $sel.DisplayName -Subtitle "$($sel.UserPrincipalName)  |  Status: $($sel.AccountStatus)  |  Click 'Check Selected User' (or double-click) to scan" -Results @() -ViewMode "Single" -ExportSlug ($sel.UserPrincipalName -replace '[^a-zA-Z0-9._-]', '_')
        $lblStatTotal.Text        = "-"
        $lblStatFullAccess.Text   = "-"
        $lblStatSendAs.Text       = "-"
        $lblStatSendOnBehalf.Text = "-"
    }
})

# Double-clicking a user row (ignoring checkbox clicks) immediately checks that user
$dgUsers.Add_MouseDoubleClick({
    param($sender, $e)
    if ($global:IsBusy) { return }
    $src = $e.OriginalSource
    if ($src -is [System.Windows.Controls.CheckBox] -or ($src -is [System.Windows.FrameworkElement] -and $src.TemplatedParent -is [System.Windows.Controls.CheckBox])) {
        return
    }
    $sel = $dgUsers.SelectedItem -as [DirectoryUserItem]
    if ($null -ne $sel) {
        Get-SingleUserMailboxAccess -SelectedUser $sel -ForceRefresh $false
    }
})

$txtResultSearch.Add_TextChanged({
    Set-AccessResultFilter
})

$cmbPermFilter.Add_SelectionChanged({
    Set-AccessResultFilter
})

$cmbAccountFilter.Add_SelectionChanged({
    Set-AccessResultFilter
})

$chkIncludeUserMailboxes.Add_Click({
    $global:IsFullIndexBuilt = $false
    $global:FullIndexResults = @()
    Update-IndexBadge
    $sel = $dgUsers.SelectedItem -as [DirectoryUserItem]
    if ($null -ne $sel) {
        $includeUserMailboxes = [bool]$chkIncludeUserMailboxes.IsChecked
        $cacheKey = "$($sel.UserPrincipalName.ToLower())|incUser=$includeUserMailboxes"
        if ($global:UserAccessCache.ContainsKey($cacheKey)) {
            Get-SingleUserMailboxAccess -SelectedUser $sel -ForceRefresh $false
        }
    }
})

$btnExportUserCsv.Add_Click({
    Export-CurrentViewReport
})

$btnExportAllCsv.Add_Click({
    Export-FullTenantReport
})

# Initial Startup Log
$window.Add_Loaded({
    Write-AppLog "Shared Mailbox Access Viewer v2.0 initialized." "INFO"
    Write-AppLog "Click 'Sign In to Exchange Online' to load users, check disabled accounts, or run a Full Tenant Review." "INFO"
})

[void]$window.ShowDialog()
