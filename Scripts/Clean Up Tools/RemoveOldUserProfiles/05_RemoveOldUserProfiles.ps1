<#
.SYNOPSIS
    Identifies and removes orphaned Active Directory and Azure AD / Entra ID user profiles on a PC.
.DESCRIPTION
    This script scans local user profiles, filters out system, local, and active profiles, and deletes orphaned AD & Azure AD profiles.
    Saves a persistent log to the Logs directory and runs in WhatIf (dry-run) mode first.
.PARAMETER Force
    Runs the cleanup silently without confirmation prompts.
.PARAMETER ExcludeUsers
    An array of usernames (domain\user) to exclude from the cleanup.
#>

[CmdletBinding(SupportsShouldProcess=$true)]
param(
    [switch]$Force,
    [switch]$DryRun,
    [switch]$ConsoleMode,
    [string[]]$ExcludeUsers
)

# Define Log Path in UK Date Format (DDMMYY)
$UKDate = (Get-Date).ToString("ddMMyy")
$LogDirectory = "$env:SystemDrive\Logs\RemoveOldUserProfiles"
$LogPath = Join-Path -Path $LogDirectory -ChildPath "RemoveOldUserProfiles_$UKDate.log"

# Ensure the log folder exists
if (-not (Test-Path -Path $LogDirectory)) {
    New-Item -Path $LogDirectory -ItemType Directory -Force | Out-Null
}

function Write-Log {
    param (
        [string]$Message,
        [string]$Level = "INFO",
        [ConsoleColor]$ForegroundColor = "White"
    )
    $Timestamp = (Get-Date).ToString("dd/MM/yy HH:mm:ss")
    $LogLine = "[$Timestamp] [$Level] $Message"
    try {
        Add-Content -Path $LogPath -Value $LogLine -ErrorAction Stop
    } catch {
        Write-Verbose "Failed to append to log file: $($_.Exception.Message)"
    }
    
    $Color = switch ($Level) {
        "SUCCESS" { "Green" }
        "WARNING" { "Yellow" }
        "ERROR"   { "Red" }
        default   { $ForegroundColor }
    }
    Write-Host $LogLine -ForegroundColor $Color
}

# 1. Gain 'System' level access permissions
if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Log "Please run as Administrator!" "ERROR"
    return
}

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

# Helper to query profiles
function Get-UserProfileList {
    $fso = New-Object -ComObject Scripting.FileSystemObject
    $regPath = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList'
    
    $regItems = @()
    try {
        $regItems = Get-ChildItem -Path $regPath -ErrorAction Stop
    } catch {
        Write-Verbose "Failed to read ProfileList registry path: $($_.Exception.Message)"
    }
    
    $regItems |
        Where-Object { $_.PSChildName -match '^S-1-(5-21|12-1)-' } |
        ForEach-Object {
            $sid = $_.PSChildName
            $profilePath = $_.GetValue("ProfileImagePath")
            if (-not [string]::IsNullOrWhiteSpace($profilePath)) {
                $folderName = Split-Path $profilePath -Leaf
                $username = if ($sid -match '^S-1-12-1-') { "AzureAD\$folderName" } else { "Unknown SID ($folderName)" }
            } else {
                $username = if ($sid -match '^S-1-12-1-') { "AzureAD\$sid [Path Missing]" } else { "Unknown SID ($sid) [Path Missing]" }
            }
            
            try {
                $account = (New-Object System.Security.Principal.SecurityIdentifier($sid)).Translate([System.Security.Principal.NTAccount])
                $username = $account.Value
            } catch {}

            $size = 0
            if ($profilePath -and (Test-Path -Path $profilePath -PathType Container)) {
                try {
                    $fsoSize = $fso.GetFolder($profilePath).Size
                    if ($null -ne $fsoSize) { $size = $fsoSize }
                } catch {}

                # Fallback if COM object silently failed or returned null
                if ($size -eq 0) {
                    try { 
                        $fallbackSize = (Get-ChildItem -LiteralPath $profilePath -Recurse -File -Force -ErrorAction Stop | Measure-Object -Property Length -Sum).Sum
                        if ($null -ne $fallbackSize) { $size = $fallbackSize }
                    } catch {}
                }
            }

            $isActive = Test-Path "Registry::HKEY_USERS\$sid"
            try {
                $consoleUser = (Get-CimInstance -ClassName Win32_ComputerSystem).UserName
                if ($consoleUser -and $username -eq $consoleUser) {
                    $isActive = $true
                }
            } catch {}

            [PSCustomObject]@{
                SID         = $sid
                ProfilePath = $profilePath
                UserName    = $username
                SizeGB      = [math]::Round($size / 1GB, 3)
                IsActive    = $isActive
            }
        }
}

# 1. Gather profiles
$currentLoggedInUserSID = ""
try {
    $currentLoggedInUserSID = ([System.Security.Principal.WindowsIdentity]::GetCurrent()).User.Value
} catch {}

$wellKnownSids = @()
if ($ExcludeUsers) {
    foreach ($user in $ExcludeUsers) {
        try {
            $wellKnownSids += (New-Object System.Security.Principal.NTAccount($user)).Translate([System.Security.Principal.UIDentifier]).Value
        } catch {}
    }
}

Write-Log "Scanning local user profiles..." "INFO" "Cyan"
$profiles = Get-UserProfileList
$profilesToRemove = @()

foreach ($profile in $profiles) {
    # Skip current logged in user
    if ($profile.SID -eq $currentLoggedInUserSID) { continue }
    # Skip explicitly excluded users
    if ($profile.SID -in $wellKnownSids) { continue }
    
    # Check if old domain account (domain\username where domain != computername and BUILTIN)
    if ($profile.UserName -like "*\*") {
        $parts = $profile.UserName.Split('\')
        $domain = $parts[0]
        if ($domain -ne $env:COMPUTERNAME -and $domain -ne "BUILTIN") {
            $profilesToRemove += $profile
        }
    } else {
        # Unresolved SIDs are likely deleted/orphaned domain accounts
        $profilesToRemove += $profile
    }
}

if ($profilesToRemove.Count -eq 0) {
    Write-Log "No orphaned AD / Azure AD user profiles found." "SUCCESS"
    return
}

Write-Log "Found $($profilesToRemove.Count) orphaned AD / Azure AD profiles." "WARNING"
$profilesToRemove | Format-Table UserName, ProfilePath, SizeGB -AutoSize | Out-String | ForEach-Object {
    if (-not [string]::IsNullOrWhiteSpace($_)) {
        Write-Host $_ -ForegroundColor Yellow
        try {
            Add-Content -Path $LogPath -Value $_ -ErrorAction Stop
        } catch {
            Write-Verbose "Failed to append table output to log file: $($_.Exception.Message)"
        }
    }
}

function Invoke-ProfileCleanup {
    foreach ($profile in $profilesToRemove) {
        try {
            Write-Log "Removing profile for $($profile.UserName)..." "INFO" "Cyan"
            if ($WhatIfPreference) {
                Write-Host "What if: Performing cleanup on profile $($profile.ProfilePath) (SID: $($profile.SID))" -ForegroundColor Gray
            } else {
                $deleted = $false
                $cimProfile = Get-CimInstance -ClassName Win32_UserProfile -Filter "SID='$($profile.SID)'"
                if ($cimProfile) {
                    Remove-CimInstance -InputObject $cimProfile -ErrorAction Stop
                    Write-Log "Successfully removed profile via CIM." "SUCCESS"
                    $deleted = $true
                } else {
                    Write-Log "Profile not found via CIM. Attempting forced manual cleanup..." "WARNING"
                }

                # Force Cleanup Fallback for Ghost SIDs
                if (-not $deleted) {
                    # 1. Delete physical folder if it exists
                    if ($profile.ProfilePath -and (Test-Path -Path $profile.ProfilePath)) {
                        try {
                            Remove-Item -Path $profile.ProfilePath -Force -Recurse -ErrorAction Stop
                            Write-Log "Force deleted stranded profile folder." "SUCCESS"
                        } catch {
                            Write-Log "Partial or failed deletion of profile folder: $($_.Exception.Message)" "WARNING"
                        }
                    }
                    
                    # 2. Delete the dead registry key
                    $regPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$($profile.SID)"
                    if (Test-Path -Path $regPath) {
                        try {
                            Remove-Item -Path $regPath -Force -Recurse -ErrorAction Stop
                            Write-Log "Successfully purged dead registry key." "SUCCESS"
                        } catch {
                            Write-Log "Failed to purge dead registry key: $($_.Exception.Message)" "WARNING"
                        }
                    }
                }
            }
        } catch {
            Write-Log "Failed to remove profile: $($_.Exception.Message)" "ERROR"
        }
    }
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
            BrushChromeBar     = '#CC070D19'
            BrushHairline      = '#1CFFFFFF'
            BrushCardBg        = '#B30D192E'
            BrushCardBorder    = '#26354D'
            BrushInputBg       = '#C7070D1A'
            BrushLogBg         = '#E6050A14'
            BrushTextPrimary   = '#F8FAFC'
            BrushTextSecondary = '#CBD5E1'
            BrushTextMuted     = '#94A3B8'
            BrushAccent        = '#2DD4BF'
            BrushAccentHover   = '#5EEAD4'
            BrushAccentPressed = '#14B8A6'
            BrushAccentFg      = '#042F2E'
            BrushAccentTint    = '#242DD4BF'
            BrushAccentBorder  = '#6B2DD4BF'
            BrushSecBtnBg      = '#14FFFFFF'
            BrushSecBtnHover   = '#24FFFFFF'
            BrushScrollThumb   = '#26354D'
            BrushDangerBg      = '#7F1D1D'
            BrushDangerHover   = '#991B1B'
            BrushDangerBorder  = '#EF4444'
            BrushDangerFg      = '#FEE2E2'
            BrushOk            = '#34D399'
            BrushErr           = '#F87171'
        }
    } else {
        $canvasBrush = $conv.ConvertFromString('#F8F9FF')
        $map = @{
            BrushChromeBar     = '#F2FFFFFF'
            BrushHairline      = '#190F172A'
            BrushCardBg        = '#FFFFFFFF'
            BrushCardBorder    = '#CBD5E1'
            BrushInputBg       = '#F8FAFC'
            BrushLogBg         = '#F1F5F9'
            BrushTextPrimary   = '#0F172A'
            BrushTextSecondary = '#334155'
            BrushTextMuted     = '#64748B'
            BrushAccent        = '#2563EB'
            BrushAccentHover   = '#1D4ED8'
            BrushAccentPressed = '#1E40AF'
            BrushAccentFg      = '#FFFFFF'
            BrushAccentTint    = '#DBEAFE'
            BrushAccentBorder  = '#592563EB'
            BrushSecBtnBg      = '#FFFFFF'
            BrushSecBtnHover   = '#F1F5F9'
            BrushScrollThumb   = '#CBD5E1'
            BrushDangerBg      = '#DC2626'
            BrushDangerHover   = '#B91C1C'
            BrushDangerBorder  = '#B91C1C'
            BrushDangerFg      = '#FFFFFF'
            BrushOk            = '#059669'
            BrushErr           = '#DC2626'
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

function Initialize-StandardGuiWindow {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Window]$Window,

        [switch]$PreserveSize
    )

    $fontFiles = @('Figtree-Regular.ttf', 'Figtree-SemiBold.ttf', 'Figtree-Bold.ttf')
    $resolvedFontDir = $null

    $searchRoot = if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
        $PSScriptRoot
    } elseif (-not [string]::IsNullOrWhiteSpace($PSCommandPath)) {
        Split-Path -Path $PSCommandPath -Parent
    } else {
        $null
    }

    if ($searchRoot) {
        $probe = $searchRoot
        for ($i = 0; $i -lt 5 -and -not [string]::IsNullOrWhiteSpace($probe); $i++) {
            $candidateDir = Join-Path -Path $probe -ChildPath 'assets\fonts'
            if (Test-Path -Path (Join-Path -Path $candidateDir -ChildPath 'Figtree-Regular.ttf') -PathType Leaf) {
                $resolvedFontDir = $candidateDir
                break
            }
            $probe = Split-Path -Path $probe -Parent
        }
    }

    if (-not $resolvedFontDir) {
        $cacheDir = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'PowerShellGui\fonts'
        try {
            if (-not (Test-Path -Path $cacheDir)) {
                New-Item -Path $cacheDir -ItemType Directory -Force -ErrorAction Stop | Out-Null
            }
            $allCached = $true
            foreach ($ff in $fontFiles) {
                if (-not (Test-Path -Path (Join-Path -Path $cacheDir -ChildPath $ff) -PathType Leaf)) {
                    $allCached = $false
                    break
                }
            }
            if (-not $allCached) {
                [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
                $prevProgress = $ProgressPreference
                $ProgressPreference = 'SilentlyContinue'
                try {
                    foreach ($ff in $fontFiles) {
                        $dest = Join-Path -Path $cacheDir -ChildPath $ff
                        if (-not (Test-Path -Path $dest -PathType Leaf)) {
                            $url = "https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/assets/fonts/$ff"
                            Invoke-WebRequest -Uri $url -OutFile $dest -UseBasicParsing -TimeoutSec 15 -ErrorAction Stop
                        }
                    }
                } finally {
                    $ProgressPreference = $prevProgress
                }
            }
            if (Test-Path -Path (Join-Path -Path $cacheDir -ChildPath 'Figtree-Regular.ttf') -PathType Leaf) {
                $resolvedFontDir = $cacheDir
            }
        } catch {
            Write-Verbose "Figtree font download skipped: $($_.Exception.Message)"
        }
    }

    if ($resolvedFontDir) {
        $fontUri = ([System.Uri](($resolvedFontDir.TrimEnd('\') + '\'))).AbsoluteUri
        $Window.FontFamily = New-Object System.Windows.Media.FontFamily ("$($fontUri)#Figtree, Segoe UI Variable, Segoe UI")
    } else {
        $Window.FontFamily = New-Object System.Windows.Media.FontFamily ('Segoe UI Variable, Segoe UI')
    }

    if (-not $PreserveSize) {
        $workArea = [System.Windows.SystemParameters]::WorkArea
        $targetWidth  = [Math]::Round([Math]::Min($workArea.Width - 24,  [Math]::Max(860, [Math]::Min(1440, $workArea.Width * 0.70))))
        $targetHeight = [Math]::Round([Math]::Min($workArea.Height - 24, [Math]::Max(640, [Math]::Min(900,  $workArea.Height * 0.80))))

        $Window.WindowStartupLocation = [System.Windows.WindowStartupLocation]::Manual
        $Window.Width      = $targetWidth
        $Window.Height     = $targetHeight
        $Window.MinWidth   = [Math]::Min(860, [int]$targetWidth)
        $Window.MinHeight  = [Math]::Min(640, [int]$targetHeight)
        $Window.Left       = [Math]::Round($workArea.Left + (($workArea.Width - $targetWidth) / 2))
        $Window.Top        = [Math]::Round($workArea.Top + (($workArea.Height - $targetHeight) / 2))
        $Window.ResizeMode = [System.Windows.ResizeMode]::CanResize
    }
}

# Execution Flow
if (-not [Environment]::UserInteractive) {
    Write-Log "Non-interactive session detected. Forcing Console Mode." "WARNING" "Yellow"
    $ConsoleMode = $true
}

if (-not $Force -and -not $DryRun -and -not $ConsoleMode -and [System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    $relaunchPath = if ($PSScriptRoot -and $MyInvocation.MyCommand.Name) {
        Join-Path -Path $PSScriptRoot -ChildPath $MyInvocation.MyCommand.Name
    } elseif ($PSCommandPath) {
        $PSCommandPath
    } else {
        $cacheDir = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'RemoveOldUserProfiles'
        if (-not (Test-Path -Path $cacheDir)) {
            New-Item -Path $cacheDir -ItemType Directory -Force | Out-Null
        }
        $cachedScript = Join-Path -Path $cacheDir -ChildPath '05_RemoveOldUserProfiles.ps1'
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri 'https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Clean%20Up%20Tools/RemoveOldUserProfiles/05_RemoveOldUserProfiles.ps1' -OutFile $cachedScript -UseBasicParsing -ErrorAction Stop
        $cachedScript
    }
    Start-Process -FilePath 'powershell.exe' -ArgumentList "-STA -ExecutionPolicy Bypass -NoProfile -File `"$relaunchPath`""
    exit
}

if ($Force) {
    $WhatIfPreference = $false
    Invoke-ProfileCleanup
} elseif ($DryRun) {
    Write-Log "=== STARTING WHATIF DRY-RUN (Strict Mode) ===" "WARNING"
    $WhatIfPreference = $true
    Invoke-ProfileCleanup
    Write-Log "Strict DryRun completed. No changes were made." "INFO" "Gray"
} elseif ($ConsoleMode) {
    Write-Log "Launching interactive console selection menu..." "INFO" "Cyan"
    Write-Host "`nAll profiles below will be permanently deleted. Select the ones you want to delete:" -ForegroundColor Yellow
    for ($i = 0; $i -lt $profilesToRemove.Count; $i++) {
        $profile = $profilesToRemove[$i]
        $activeTag = if ($profile.IsActive) { " [ACTIVE USER]" } else { "" }
        Write-Host "[$i] $($profile.UserName)$activeTag | Size: $($profile.SizeGB) GB"
    }
    
    Write-Host ""
    $selection = Read-Host "Enter numbers to DELETE separated by commas (e.g. 0,2,3), or 'all' to delete everything, or 'none' to cancel"
    
    if ($selection -eq 'none' -or [string]::IsNullOrWhiteSpace($selection)) {
        Write-Log "Cancelled by user. No changes were made." "INFO" "Gray"
    } elseif ($selection -eq 'all') {
        Write-Log "=== RUNNING REAL CLEANUP ===" "SUCCESS"
        $WhatIfPreference = $false
        Invoke-ProfileCleanup
    } else {
        $approvedProfiles = @()
        $indexes = $selection -split ',' | ForEach-Object { $_.Trim() }
        foreach ($index in $indexes) {
            if ($index -match '^\d+$') {
                $idx = [int]$index
                if ($idx -ge 0 -and $idx -lt $profilesToRemove.Count) {
                    $approvedProfiles += $profilesToRemove[$idx]
                }
            }
        }
        
        $profilesToRemove = $approvedProfiles
        if ($profilesToRemove.Count -eq 0) {
            Write-Log "No valid profiles selected. No changes were made." "INFO" "Gray"
        } else {
            Write-Log "=== RUNNING REAL CLEANUP ===" "SUCCESS"
            $WhatIfPreference = $false
            Invoke-ProfileCleanup
        }
    }
} else {
    Write-Log "Launching interactive profile selection menu..." "INFO" "Cyan"
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

    [xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Remove Old User Profiles v2.0.0"
        WindowStartupLocation="Manual"
        ResizeMode="CanResize"
        Topmost="True"
        Background="#091122"
        Foreground="{DynamicResource BrushTextPrimary}"
        UseLayoutRounding="True"
        SnapsToDevicePixels="True">
    <Window.Resources>
        <SolidColorBrush x:Key="BrushCanvas" Color="#091122"/>
        <SolidColorBrush x:Key="BrushChromeBar" Color="#CC070D19"/>
        <SolidColorBrush x:Key="BrushHairline" Color="#1CFFFFFF"/>
        <SolidColorBrush x:Key="BrushCardBg" Color="#B30D192E"/>
        <SolidColorBrush x:Key="BrushCardBorder" Color="#26354D"/>
        <SolidColorBrush x:Key="BrushInputBg" Color="#C7070D1A"/>
        <SolidColorBrush x:Key="BrushLogBg" Color="#E6050A14"/>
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
        <SolidColorBrush x:Key="BrushScrollThumb" Color="#26354D"/>
        <SolidColorBrush x:Key="BrushDangerBg" Color="#7F1D1D"/>
        <SolidColorBrush x:Key="BrushDangerHover" Color="#991B1B"/>
        <SolidColorBrush x:Key="BrushDangerBorder" Color="#EF4444"/>
        <SolidColorBrush x:Key="BrushDangerFg" Color="#FEE2E2"/>
        <SolidColorBrush x:Key="BrushOk" Color="#34D399"/>
        <SolidColorBrush x:Key="BrushErr" Color="#F87171"/>

        <Style TargetType="ScrollBar">
            <Setter Property="Width" Value="8"/>
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ScrollBar">
                        <Grid Background="Transparent">
                            <Track x:Name="PART_Track" IsDirectionReversed="True">
                                <Track.Thumb>
                                    <Thumb>
                                        <Thumb.Template>
                                            <ControlTemplate TargetType="Thumb">
                                                <Border Background="{DynamicResource BrushScrollThumb}" CornerRadius="4" Margin="1"/>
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

        <Style x:Key="SecondaryBtnStyle" TargetType="Button">
            <Setter Property="Height" Value="32"/>
            <Setter Property="Background" Value="{DynamicResource BrushSecBtnBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextSecondary}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushCardBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="14,0"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="BtnBorder" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="BtnBorder" Property="Background" Value="{DynamicResource BrushSecBtnHover}"/>
                                <Setter TargetName="BtnBorder" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="DangerCtaStyle" TargetType="Button">
            <Setter Property="Height" Value="32"/>
            <Setter Property="Background" Value="{DynamicResource BrushDangerBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushDangerFg}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushDangerBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="18,0"/>
            <Setter Property="FontSize" Value="12.5"/>
            <Setter Property="FontWeight" Value="Bold"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="BtnBorder" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="BtnBorder" Property="Background" Value="{DynamicResource BrushDangerHover}"/></Trigger>
                            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="ListBoxItem">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
            <Setter Property="HorizontalContentAlignment" Value="Stretch"/>
            <Setter Property="Padding" Value="12,8"/>
            <Setter Property="Margin" Value="0,0,0,2"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ListBoxItem">
                        <Border x:Name="ItemBorder" Background="{TemplateBinding Background}" BorderBrush="{DynamicResource BrushHairline}" BorderThickness="0,0,0,1" Padding="{TemplateBinding Padding}">
                            <ContentPresenter/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="ItemBorder" Property="Background" Value="{DynamicResource BrushSecBtnBg}"/>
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
        </Grid.RowDefinitions>

        <!-- Band 1: Tool-Only Header + System Theme Toggle -->
        <Border Grid.Row="0" Background="{DynamicResource BrushChromeBar}" BorderBrush="{DynamicResource BrushHairline}" BorderThickness="0,0,0,1" Padding="24,14">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <StackPanel Grid.Column="0" VerticalAlignment="Center">
                    <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                        <TextBlock Text="Remove Old User Profiles" FontSize="17" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextPrimary}"/>
                        <Border Margin="10,0,0,0" Background="{DynamicResource BrushAccentTint}" BorderBrush="{DynamicResource BrushAccentBorder}" BorderThickness="1" CornerRadius="4" Padding="8,2" VerticalAlignment="Center">
                            <TextBlock Text="v2.0.0" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource BrushAccent}"/>
                        </Border>
                    </StackPanel>
                    <TextBlock Text="All ticked profiles below will be permanently deleted. Untick any you want to keep." FontSize="12" Foreground="{DynamicResource BrushTextMuted}" Margin="0,3,0,0"/>
                </StackPanel>
                <Button x:Name="BtnThemeToggle" Grid.Column="1" Style="{StaticResource SecondaryBtnStyle}" VerticalAlignment="Center" ToolTip="Follows Windows system light/dark theme automatically; click to toggle.">
                    <TextBlock x:Name="TxtThemeLabel" Text="Theme: System (Dark)"/>
                </Button>
            </Grid>
        </Border>

        <!-- Band 2: Flush Workspace -->
        <Grid Grid.Row="1" Margin="24,16,24,16">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
            </Grid.RowDefinitions>
            <TextBlock x:Name="TxtSectionHeading" Grid.Row="0" Text="ORPHANED PROFILES DETECTED (0)" FontSize="11" FontWeight="Bold" Foreground="{DynamicResource BrushAccent}" Margin="0,0,0,10"/>
            <Border Grid.Row="1" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Padding="4">
                <ListBox x:Name="LstProfiles" Background="Transparent" BorderThickness="0" ScrollViewer.HorizontalScrollBarVisibility="Disabled">
                    <ListBox.ItemTemplate>
                        <DataTemplate>
                            <Grid>
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="Auto"/>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="Auto"/>
                                </Grid.ColumnDefinitions>
                                <CheckBox Grid.Column="0" IsChecked="{Binding IsSelected, Mode=TwoWay}" VerticalAlignment="Center" Margin="0,0,12,0" Cursor="Hand"/>
                                <StackPanel Grid.Column="1" VerticalAlignment="Center">
                                    <StackPanel Orientation="Horizontal">
                                        <TextBlock Text="{Binding UserName}" FontSize="13" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextPrimary}" VerticalAlignment="Center"/>
                                        <Border Visibility="{Binding ActiveBadgeVisibility}" Margin="8,0,0,0" Background="{DynamicResource BrushDangerBg}" BorderBrush="{DynamicResource BrushDangerBorder}" BorderThickness="1" CornerRadius="4" Padding="6,1" VerticalAlignment="Center">
                                            <TextBlock Text="ACTIVE USER" FontSize="10" FontWeight="Bold" Foreground="{DynamicResource BrushDangerFg}"/>
                                        </Border>
                                    </StackPanel>
                                    <TextBlock Text="{Binding ProfilePath}" FontFamily="Cascadia Mono, Consolas" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" Margin="0,2,0,0" TextTrimming="CharacterEllipsis"/>
                                </StackPanel>
                                <TextBlock Grid.Column="2" Text="{Binding SizeDisplay}" FontFamily="Cascadia Mono, Consolas" FontSize="12.5" FontWeight="SemiBold" Foreground="{DynamicResource BrushAccent}" VerticalAlignment="Center" Margin="16,0,4,0"/>
                            </Grid>
                        </DataTemplate>
                    </ListBox.ItemTemplate>
                </ListBox>
            </Border>
        </Grid>

        <!-- Band 3: Single-Row Footer (Left Log Path | Right Horizontal Cluster) -->
        <Border Grid.Row="2" Background="{DynamicResource BrushChromeBar}" BorderBrush="{DynamicResource BrushHairline}" BorderThickness="0,1,0,0" Padding="24,12">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBlock x:Name="TxtFooterHint" Grid.Column="0" VerticalAlignment="Center" FontFamily="Cascadia Mono, Consolas" Foreground="{DynamicResource BrushTextMuted}" FontSize="11.5" TextTrimming="CharacterEllipsis" Margin="0,0,16,0" Text="Log: C:\Logs\RemoveOldUserProfiles\"/>
                <StackPanel Grid.Column="1" Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
                    <Button x:Name="BtnSelectAll" Style="{StaticResource SecondaryBtnStyle}" Content="Select All" Margin="0,0,8,0"/>
                    <Button x:Name="BtnClear" Style="{StaticResource SecondaryBtnStyle}" Content="Clear" Margin="0,0,8,0"/>
                    <Button x:Name="BtnCancel" Style="{StaticResource SecondaryBtnStyle}" Content="Cancel" Margin="0,0,8,0" IsCancel="True"/>
                    <Button x:Name="BtnDelete" Style="{StaticResource DangerCtaStyle}" Content="Delete Selected"/>
                </StackPanel>
            </Grid>
        </Border>
    </Grid>
</Window>
'@

    $reader = New-Object System.Xml.XmlNodeReader $xaml
    $window = [System.Windows.Markup.XamlReader]::Load($reader)
    Initialize-StandardGuiWindow -Window $window

    $txtThemeLabel     = $window.FindName('TxtThemeLabel')
    $btnThemeToggle    = $window.FindName('BtnThemeToggle')
    $txtSectionHeading = $window.FindName('TxtSectionHeading')
    $lstProfiles       = $window.FindName('LstProfiles')
    $txtFooterHint     = $window.FindName('TxtFooterHint')
    $btnSelectAll      = $window.FindName('BtnSelectAll')
    $btnClear          = $window.FindName('BtnClear')
    $btnCancel         = $window.FindName('BtnCancel')
    $btnDelete         = $window.FindName('BtnDelete')

    $txtSectionHeading.Text = "ORPHANED PROFILES DETECTED ($($profilesToRemove.Count))"
    $txtFooterHint.Text = "Log: $LogPath"

    $profileViewItems = @(
        foreach ($profile in $profilesToRemove) {
            [PSCustomObject]@{
                IsSelected            = (-not $profile.IsActive)
                UserName              = $profile.UserName
                ProfilePath           = if ($profile.ProfilePath) { $profile.ProfilePath } else { '[Path Missing]' }
                SizeDisplay           = "$($profile.SizeGB) GB"
                ActiveBadgeVisibility = if ($profile.IsActive) { 'Visible' } else { 'Collapsed' }
                SourceProfile         = $profile
            }
        }
    )
    $lstProfiles.ItemsSource = $profileViewItems

    $Script:IsDarkTheme = Get-SystemIsDarkTheme
    $Script:IsSystemThemeAuto = $true
    Set-StandardGuiTheme -Window $window -IsDark $Script:IsDarkTheme -ThemeLabel $txtThemeLabel -IsSystemAuto $true

    $window.Add_SourceInitialized({
        Set-StandardGuiTheme -Window $window -IsDark $Script:IsDarkTheme -ThemeLabel $txtThemeLabel -IsSystemAuto $Script:IsSystemThemeAuto
    })

    $userPrefHandler = [Microsoft.Win32.UserPreferenceChangedEventHandler]{
        param($sender, $e)
        if ($e.Category -eq [Microsoft.Win32.UserPreferenceCategory]::General -and $Script:IsSystemThemeAuto) {
            $window.Dispatcher.Invoke([Action]{
                $Script:IsDarkTheme = Get-SystemIsDarkTheme
                Set-StandardGuiTheme -Window $window -IsDark $Script:IsDarkTheme -ThemeLabel $txtThemeLabel -IsSystemAuto $true
            })
        }
    }
    [Microsoft.Win32.SystemEvents]::add_UserPreferenceChanged($userPrefHandler)
    $window.Add_Closed({
        try { [Microsoft.Win32.SystemEvents]::remove_UserPreferenceChanged($userPrefHandler) } catch {}
    })

    $btnThemeToggle.Add_Click({
        $Script:IsSystemThemeAuto = $false
        $Script:IsDarkTheme = -not $Script:IsDarkTheme
        Set-StandardGuiTheme -Window $window -IsDark $Script:IsDarkTheme -ThemeLabel $txtThemeLabel -IsSystemAuto $false
    })

    $btnSelectAll.Add_Click({
        foreach ($item in $profileViewItems) { $item.IsSelected = $true }
        $lstProfiles.Items.Refresh()
    })

    $btnClear.Add_Click({
        foreach ($item in $profileViewItems) { $item.IsSelected = $false }
        $lstProfiles.Items.Refresh()
    })

    $btnCancel.Add_Click({
        $window.DialogResult = $false
        $window.Close()
    })

    $btnDelete.Add_Click({
        $window.DialogResult = $true
        $window.Close()
    })

    $result = $window.ShowDialog()

    if ($result -eq $true) {
        $approvedProfiles = @()
        foreach ($item in $profileViewItems) {
            if ($item.IsSelected) {
                $approvedProfiles += $item.SourceProfile
            }
        }

        $profilesToRemove = $approvedProfiles
        if ($profilesToRemove.Count -eq 0) {
            Write-Log "All profiles were unchecked. No changes were made." "INFO" "Gray"
        } else {
            Write-Log "=== RUNNING REAL CLEANUP ===" "SUCCESS"
            $WhatIfPreference = $false
            Invoke-ProfileCleanup
        }
    } else {
        Write-Log "Cancelled by user. No changes were made." "INFO" "Gray"
    }
}
