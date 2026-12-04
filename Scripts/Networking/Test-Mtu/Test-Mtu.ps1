<#
.SYNOPSIS
    Path MTU, PMTUD Blackhole Diagnostic & Adapter Optimization WPF GUI Tool.

.DESCRIPTION
    Standalone single-file WPF PowerShell utility to diagnose Path MTU mismatches,
    detect silent HTTPS PMTUD blackholes (such as fast.com hanging while smaller
    sites load), and optionally step-test/benchmark candidate MTU values on an
    elevated Windows IPv4 network adapter with guaranteed auto-revert safety.

    Capabilities:
    1. Active IPv4 Adapter Baseline: Lists active IPv4 NICs with link speed, IP,
       default gateway, and current NlMtuBytes. Shows elevation state and supports
       one-click UAC relaunch.
    2. Exact Path MTU Discovery (No Admin): Uses .NET Ping with DontFragment=true
       to binary-search 1200..1500 byte IPv4 MTUs across 1.1.1.1, 8.8.8.8,
       fast.com, and optional custom targets in under a second.
    3. HTTPS PMTUD Blackhole Check: Compares a small HTTPS control fetch against
       fast.com and a ~250 KB payload download on fresh TCP/TLS connections to
       distinguish ICMP blocking, Path MTU mismatches, and large-frame blackholes.
    4. Step-Test & Prove Mode (Admin Only): Sweeps candidate MTUs using
       Set-NetIPInterface, flushes the Windows destination PMTU cache, measures
       ICMP DF, fast.com HTTPS, latency, and throughput (Mbps), and always reverts
       to the original NIC MTU unless explicitly applied by the user.

.PARAMETER InterfaceIndex
    Optional InterfaceIndex to pre-select on startup (used across UAC relaunch).

.PARAMETER CustomTarget
    Optional custom host or IPv4 address to pre-fill in the target input box.

.EXAMPLE
    .\Test-Mtu.ps1
    Launches the Path MTU Diagnostic Tool WPF GUI.

.EXAMPLE
    .\Test-Mtu.ps1 -InterfaceIndex 12 -CustomTarget "vpn.example.com"
    Launches with InterfaceIndex 12 pre-selected and a custom diagnostic target.

.NOTES
    Script Name:   Test-Mtu.ps1
    Author:        JP
    Version:       1.0.0
    Created:       04/12/26
    Last Modified: 04/12/26
    Requires:      PowerShell 5.1 or PowerShell 7+ (Windows Desktop)
    Log Path:      C:\Logs\Test-Mtu\ (fallback: %LOCALAPPDATA%\Logs\Test-Mtu\)
#>

[CmdletBinding()]
param (
    [Parameter(Mandatory = $false)]
    [int]$InterfaceIndex = 0,

    [Parameter(Mandatory = $false)]
    [string]$CustomTarget = ''
)

$ErrorActionPreference = 'Stop'

# -------------------------------------------------------------------------
# Relaunch Path Resolver (Supports Local Execution & irm | iex)
# -------------------------------------------------------------------------
function Get-RelaunchScriptPath {
    [CmdletBinding()]
    param()

    $candidate = $null
    if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot) -and -not [string]::IsNullOrWhiteSpace($MyInvocation.MyCommand.Name)) {
        $joined = Join-Path -Path $PSScriptRoot -ChildPath $MyInvocation.MyCommand.Name
        if (Test-Path -Path $joined -PathType Leaf) {
            $candidate = $joined
        }
    }
    if (-not $candidate -and -not [string]::IsNullOrWhiteSpace($PSCommandPath)) {
        if (Test-Path -Path $PSCommandPath -PathType Leaf) {
            $candidate = $PSCommandPath
        }
    }
    if ($candidate) {
        return $candidate
    }

    $cacheRoot = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'Test-Mtu'
    if (-not (Test-Path -Path $cacheRoot)) {
        New-Item -Path $cacheRoot -ItemType Directory -Force | Out-Null
    }
    $cachedScript = Join-Path -Path $cacheRoot -ChildPath 'Test-Mtu.ps1'

    $selfText = $null
    try {
        if ($MyInvocation.MyCommand.ScriptBlock -and $MyInvocation.MyCommand.ScriptBlock.Ast) {
            $selfText = $MyInvocation.MyCommand.ScriptBlock.Ast.Extent.Text
        }
    } catch {
        Write-Verbose "AST self-capture unavailable: $($_.Exception.Message)"
    }

    if (-not [string]::IsNullOrWhiteSpace($selfText) -and $selfText -match 'Win11ChromeHelper') {
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($cachedScript, $selfText, $utf8NoBom)
        return $cachedScript
    }

    try {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor 3072
    } catch {
        Write-Verbose "TLS protocol setup warning: $($_.Exception.Message)"
    }
    $rawUrl = 'https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Networking/Test-Mtu/Test-Mtu.ps1'
    Invoke-WebRequest -Uri $rawUrl -OutFile $cachedScript -UseBasicParsing -TimeoutSec 20 -ErrorAction Stop
    return $cachedScript
}

# -------------------------------------------------------------------------
# STA Threading Enforcement (Required for WPF)
# -------------------------------------------------------------------------
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    $relaunchPath = Get-RelaunchScriptPath
    $argParts = @(
        '-STA',
        '-ExecutionPolicy', 'Bypass',
        '-NoProfile',
        '-WindowStyle', 'Hidden',
        '-File', "`"$relaunchPath`""
    )
    if ($InterfaceIndex -gt 0) {
        $argParts += @('-InterfaceIndex', "$InterfaceIndex")
    }
    if (-not [string]::IsNullOrWhiteSpace($CustomTarget)) {
        $safeTarget = $CustomTarget.Replace('"', '')
        $argParts += @('-CustomTarget', "`"$safeTarget`"")
    }
    Start-Process -FilePath 'powershell.exe' -ArgumentList ($argParts -join ' ') | Out-Null
    exit
}

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

# -------------------------------------------------------------------------
# Script State, Elevation & Logging
# -------------------------------------------------------------------------
function Get-IsElevated {
    [CmdletBinding()]
    param()
    try {
        $identity = [System.Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object System.Security.Principal.WindowsPrincipal($identity)
        return $principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch {
        return $false
    }
}

$Script:LogLock = New-Object System.Object
$Script:LogDir = $null
$Script:LogFilePath = $null
$Script:PendingUiLogs = [System.Collections.Concurrent.ConcurrentQueue[string]]::new()

function Initialize-MtuLogPath {
    [CmdletBinding()]
    param()

    $fileName = "Test-Mtu_$(Get-Date -Format 'yyyy-MM-dd').log"
    $candidates = @(
        'C:\Logs\Test-Mtu',
        (Join-Path -Path $env:LOCALAPPDATA -ChildPath 'Logs\Test-Mtu')
    )

    foreach ($dir in $candidates) {
        try {
            if (-not (Test-Path -Path $dir)) {
                New-Item -Path $dir -ItemType Directory -Force -ErrorAction Stop | Out-Null
            }
            $probeFile = Join-Path -Path $dir -ChildPath '.write-test.tmp'
            [System.IO.File]::WriteAllText($probeFile, 'ok', (New-Object System.Text.UTF8Encoding($false)))
            Remove-Item -Path $probeFile -Force -ErrorAction SilentlyContinue
            $Script:LogDir = $dir
            $Script:LogFilePath = Join-Path -Path $dir -ChildPath $fileName
            return $Script:LogFilePath
        } catch {
            Write-Verbose "Log directory '$dir' unavailable: $($_.Exception.Message)"
        }
    }

    $Script:LogDir = $env:TEMP
    $Script:LogFilePath = Join-Path -Path $env:TEMP -ChildPath $fileName
    return $Script:LogFilePath
}

function Write-MtuLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')]
        [string]$Level = 'INFO',

        [switch]$NoUiQueue
    )

    $ts = Get-Date -Format 'dd/MM/yy HH:mm:ss'
    $line = "[$ts] [$Level] $Message"

    if (-not $NoUiQueue) {
        $Script:PendingUiLogs.Enqueue($line)
    }

    if (-not [string]::IsNullOrWhiteSpace($Script:LogFilePath)) {
        $entered = $false
        try {
            [System.Threading.Monitor]::Enter($Script:LogLock, [ref]$entered)
            [System.IO.File]::AppendAllText(
                $Script:LogFilePath,
                ($line + [Environment]::NewLine),
                (New-Object System.Text.UTF8Encoding($false))
            )
        } catch {
            Write-Verbose "Failed writing log entry: $($_.Exception.Message)"
        } finally {
            if ($entered) {
                [System.Threading.Monitor]::Exit($Script:LogLock)
            }
        }
    }
}

function Get-PendingRevertBreadcrumbPath {
    [CmdletBinding()]
    param()
    $dir = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'Test-Mtu'
    if (-not (Test-Path -Path $dir)) {
        New-Item -Path $dir -ItemType Directory -Force | Out-Null
    }
    return (Join-Path -Path $dir -ChildPath 'pending-revert.json')
}

function Save-PendingRevertState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [int]$TargetInterfaceIndex,

        [Parameter(Mandatory = $true)]
        [string]$AdapterName,

        [Parameter(Mandatory = $true)]
        [int]$OriginalMtu
    )
    try {
        $path = Get-PendingRevertBreadcrumbPath
        $payload = [PSCustomObject]@{
            InterfaceIndex = $TargetInterfaceIndex
            AdapterName    = $AdapterName
            OriginalMtu    = $OriginalMtu
            SavedAt        = (Get-Date -Format 'dd/MM/yy HH:mm:ss')
        } | ConvertTo-Json -Compress
        [System.IO.File]::WriteAllText($path, $payload, (New-Object System.Text.UTF8Encoding($false)))
    } catch {
        Write-Verbose "Could not write revert breadcrumb: $($_.Exception.Message)"
    }
}

function Get-PendingRevertState {
    [CmdletBinding()]
    param()
    try {
        $path = Get-PendingRevertBreadcrumbPath
        if (Test-Path -Path $path -PathType Leaf) {
            $raw = Get-Content -Path $path -Raw -ErrorAction Stop
            if (-not [string]::IsNullOrWhiteSpace($raw)) {
                return ($raw | ConvertFrom-Json -ErrorAction Stop)
            }
        }
    } catch {
        Write-Verbose "Could not read revert breadcrumb: $($_.Exception.Message)"
    }
    return $null
}

function Clear-PendingRevertState {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    try {
        $path = Get-PendingRevertBreadcrumbPath
        if ((Test-Path -Path $path -PathType Leaf) -and $PSCmdlet.ShouldProcess($path, 'Remove pending MTU revert breadcrumb')) {
            Remove-Item -Path $path -Force -ErrorAction SilentlyContinue
        }
    } catch {
        Write-Verbose "Could not remove revert breadcrumb: $($_.Exception.Message)"
    }
}

# -------------------------------------------------------------------------
# Painted Windows 11 Chrome & Uniform Theme Helpers
# -------------------------------------------------------------------------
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

            uint captionBgr = isDark ? 0x0026160Fu : 0x00FFFFFFu;
            uint textBgr    = isDark ? 0x00FCFAF8u : 0x002A170Fu;
            uint borderBgr  = isDark ? 0x003B291Eu : 0x00E1D5CBu;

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
    try {
        Add-Type -TypeDefinition $chromeCSharp -Language CSharp -ErrorAction Stop
    } catch {
        Write-Verbose "Win11ChromeHelper registration skipped: $($_.Exception.Message)"
    }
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
    } catch {
        Write-Verbose "Theme detection fallback to dark: $($_.Exception.Message)"
    }
    return $true
}

function Set-StandardGuiTheme {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Window]$Window,

        [Parameter(Mandatory = $true)]
        [bool]$IsDark,

        [System.Windows.Controls.TextBlock]$ThemeLabel = $null,
        [bool]$IsSystemAuto = $true
    )

    if (-not $PSCmdlet.ShouldProcess($Window.Title, 'Apply theme resources')) { return }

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
            BrushOkBorder       = '#6634D399'
            BrushWarn           = '#FBBF24'
            BrushWarnTint       = '#24FBBF24'
            BrushWarnBorder     = '#66FBBF24'
            BrushErr            = '#F87171'
            BrushErrTint        = '#26EF4444'
            BrushErrBorder      = '#66EF4444'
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
            BrushOkBorder       = '#6EE7B7'
            BrushWarn           = '#B45309'
            BrushWarnTint       = '#FEF3C7'
            BrushWarnBorder     = '#FCD34D'
            BrushErr            = '#DC2626'
            BrushErrTint        = '#FEE2E2'
            BrushErrBorder      = '#FCA5A5'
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
    } catch {
        Write-Verbose "DWM chrome call skipped: $($_.Exception.Message)"
    }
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
                [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor 3072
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

# -------------------------------------------------------------------------
# Core Networking, Path MTU Discovery, HTTPS Blackhole & NIC Helpers
# -------------------------------------------------------------------------
function Get-MtuProfileName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [Nullable[int]]$Mtu
    )

    if ($null -eq $Mtu -or $Mtu -le 0) { return 'Unknown' }
    switch ($Mtu) {
        1500 { return 'Standard Ethernet (1500)' }
        1492 { return 'PPPoE / DSL / FTTP (1492)' }
        1476 { return 'GRE / Tunnel Overhead (1476)' }
        1472 { return 'GRE / Encapsulation (1472)' }
        1460 { return 'Cloud / VXLAN Overlay (1460)' }
        1420 { return 'WireGuard VPN (1420)' }
        1400 { return 'IPSec / SSL VPN (1400)' }
        1360 { return 'Double-Tunnel VPN (1360)' }
        1280 { return 'IPv6 Minimum Safe (1280)' }
        default { return "Custom ($Mtu bytes)" }
    }
}

function Get-ActiveIPv4Adapter {
    [CmdletBinding()]
    param()

    $adapters = @(Get-NetAdapter -ErrorAction Stop | Where-Object { $_.Status -eq 'Up' })
    if ($adapters.Count -eq 0) { return @() }

    $ipInterfaces = @{}
    foreach ($iface in @(Get-NetIPInterface -AddressFamily IPv4 -ErrorAction SilentlyContinue)) {
        $ipInterfaces[[int]$iface.ifIndex] = $iface
    }

    $ipAddresses = @{}
    foreach ($addr in @(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue)) {
        $addrIdx = [int]$addr.InterfaceIndex
        if (-not $ipAddresses.ContainsKey($addrIdx)) {
            $ipAddresses[$addrIdx] = @()
        }
        $ipAddresses[$addrIdx] += $addr
    }

    $defaultRoutes = @{}
    foreach ($rt in @(Get-NetRoute -DestinationPrefix '0.0.0.0/0' -AddressFamily IPv4 -ErrorAction SilentlyContinue | Sort-Object -Property RouteMetric, InterfaceMetric)) {
        $rtIdx = [int]$rt.InterfaceIndex
        if (-not $defaultRoutes.ContainsKey($rtIdx)) {
            $defaultRoutes[$rtIdx] = $rt
        }
    }

    $results = @()
    foreach ($nic in $adapters) {
        $idx = [int]$nic.ifIndex
        $ipIface = $ipInterfaces[$idx]
        if ($null -eq $ipIface) { continue }

        $addrList = @($ipAddresses[$idx])
        $primaryIp = $addrList | Where-Object { $_.IPAddress -notlike '169.254.*' -and $_.IPAddress -ne '127.0.0.1' } | Select-Object -First 1
        if ($null -eq $primaryIp) {
            $primaryIp = $addrList | Select-Object -First 1
        }
        if ($null -eq $primaryIp) { continue }

        $route = $defaultRoutes[$idx]
        $gw = if ($null -ne $route) { [string]$route.NextHop } else { 'None' }
        $isDefault = ($null -ne $route)
        $mtu = if ($null -ne $ipIface.NlMtu -and [int]$ipIface.NlMtu -gt 0) {
            [int]$ipIface.NlMtu
        } elseif ($null -ne $ipIface.NlMtuBytes -and [int]$ipIface.NlMtuBytes -gt 0) {
            [int]$ipIface.NlMtuBytes
        } else {
            1500
        }
        $speed = if ([string]::IsNullOrWhiteSpace($nic.LinkSpeed)) { 'Up' } else { $nic.LinkSpeed }

        $results += [PSCustomObject]@{
            InterfaceIndex       = $idx
            Name                 = [string]$nic.Name
            InterfaceDescription = [string]$nic.InterfaceDescription
            Status               = [string]$nic.Status
            LinkSpeed            = $speed
            IPv4Address          = [string]$primaryIp.IPAddress
            Gateway              = $gw
            CurrentMtu           = $mtu
            IsDefaultRoute       = $isDefault
            RouteMetric          = if ($null -ne $route) { [int]$route.RouteMetric + [int]$ipIface.InterfaceMetric } else { 99999 }
            DisplayLabel         = "$($nic.Name)  |  $($primaryIp.IPAddress)  |  MTU $mtu  |  $speed"
        }
    }

    return @($results | Sort-Object -Property @{ Expression = 'IsDefaultRoute'; Descending = $true }, @{ Expression = 'RouteMetric'; Descending = $false }, @{ Expression = 'Name'; Descending = $false })
}

function Resolve-IPv4HostAddress {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Target
    )

    $trimmed = $Target.Trim()
    $parsedIp = $null
    if ([System.Net.IPAddress]::TryParse($trimmed, [ref]$parsedIp)) {
        if ($parsedIp.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork) {
            return [PSCustomObject]@{ Success = $true; IPAddress = $parsedIp.IPAddressToString; Error = $null }
        }
        return [PSCustomObject]@{ Success = $false; IPAddress = $null; Error = 'IPv6 literal provided; IPv4 required for 28B header probe' }
    }

    try {
        $addresses = @([System.Net.Dns]::GetHostAddresses($trimmed) | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork })
        if ($addresses.Count -gt 0) {
            return [PSCustomObject]@{ Success = $true; IPAddress = $addresses[0].IPAddressToString; Error = $null }
        }
        return [PSCustomObject]@{ Success = $false; IPAddress = $null; Error = 'Host resolved to IPv6 only (no A record)' }
    } catch {
        return [PSCustomObject]@{ Success = $false; IPAddress = $null; Error = "DNS failed: $($_.Exception.Message)" }
    }
}

function Test-IcmpPathMtu {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Target,

        [Parameter(Mandatory = $true)]
        [int]$CurrentNicMtu,

        [int]$TimeoutMs = 1200,
        [hashtable]$CancelState = $null
    )

    $resolved = Resolve-IPv4HostAddress -Target $Target
    if (-not $resolved.Success) {
        return [PSCustomObject]@{
            Target      = $Target
            ResolvedIP  = 'Unresolved'
            MaxPayload  = '-'
            PathMtu     = $null
            PathMtuText = '-'
            DiffText    = '-'
            Profile     = '-'
            RttMs       = '-'
            Status      = 'DNS / Address Error'
            Notes       = $resolved.Error
        }
    }

    $ip = $resolved.IPAddress
    $ping = New-Object System.Net.NetworkInformation.Ping
    $options = New-Object System.Net.NetworkInformation.PingOptions(128, $true)
    $lastRtt = $null

    $sendDfProbe = {
        param([int]$SizeBytes, [int]$ProbeTimeoutMs)
        $buf = New-Object byte[] $SizeBytes
        $reply = $ping.Send($ip, $ProbeTimeoutMs, $buf, $options)
        return $reply
    }

    try {
        # Step 1: Small 64-byte DF probe to distinguish ICMP blocked vs large-packet drop
        $smallOk = $false
        $smallStatus = 'TimedOut'
        for ($try = 1; $try -le 2; $try++) {
            if ($null -ne $CancelState -and $CancelState.CancelRequested) { break }
            $rSmall = & $sendDfProbe 64 $TimeoutMs
            $smallStatus = [string]$rSmall.Status
            if ($rSmall.Status -eq [System.Net.NetworkInformation.IPStatus]::Success) {
                $smallOk = $true
                $lastRtt = [int]$rSmall.RoundtripTime
                break
            }
        }

        if ($null -ne $CancelState -and $CancelState.CancelRequested) {
            return [PSCustomObject]@{
                Target = $Target; ResolvedIP = $ip; MaxPayload = '-'; PathMtu = $null; PathMtuText = '-'
                DiffText = '-'; Profile = '-'; RttMs = '-'; Status = 'Cancelled'; Notes = 'Cancelled by user'
            }
        }

        if (-not $smallOk) {
            return [PSCustomObject]@{
                Target      = $Target
                ResolvedIP  = $ip
                MaxPayload  = '-'
                PathMtu     = $null
                PathMtuText = 'Blocked'
                DiffText    = 'N/A'
                Profile     = 'ICMP Blocked'
                RttMs       = '-'
                Status      = 'ICMP Blocked'
                Notes       = "64B ICMP DF probe failed ($smallStatus); host/firewall blocks ICMP"
            }
        }

        # Step 2: Fast-path check at 1472 bytes (1500 total IPv4 MTU)
        $r1500 = & $sendDfProbe 1472 $TimeoutMs
        if ($r1500.Status -eq [System.Net.NetworkInformation.IPStatus]::Success) {
            $lastRtt = [int]$r1500.RoundtripTime
            $diff = 1500 - $CurrentNicMtu
            $diffStr = if ($diff -eq 0) { 'Match (0)' } elseif ($diff -gt 0) { "+$diff" } else { "$diff" }
            return [PSCustomObject]@{
                Target      = $Target
                ResolvedIP  = $ip
                MaxPayload  = '1472 B'
                PathMtu     = 1500
                PathMtuText = '1500'
                DiffText    = $diffStr
                Profile     = (Get-MtuProfileName -Mtu 1500)
                RttMs       = "$lastRtt ms"
                Status      = 'Pass (1500)'
                Notes       = 'Full 1500-byte frames pass without fragmentation'
            }
        }

        # Step 3: Verify lower bound 1172 bytes (1200 MTU)
        $lowOk = $false
        $rLow = & $sendDfProbe 1172 $TimeoutMs
        if ($rLow.Status -eq [System.Net.NetworkInformation.IPStatus]::Success) {
            $lowOk = $true
            $lastRtt = [int]$rLow.RoundtripTime
        } elseif ($rLow.Status -eq [System.Net.NetworkInformation.IPStatus]::TimedOut) {
            $rLowRetry = & $sendDfProbe 1172 $TimeoutMs
            if ($rLowRetry.Status -eq [System.Net.NetworkInformation.IPStatus]::Success) {
                $lowOk = $true
                $lastRtt = [int]$rLowRetry.RoundtripTime
            }
        }

        if (-not $lowOk) {
            return [PSCustomObject]@{
                Target      = $Target
                ResolvedIP  = $ip
                MaxPayload  = '< 1172 B'
                PathMtu     = 1199
                PathMtuText = '< 1200'
                DiffText    = 'Below 1200'
                Profile     = 'Severely Constrained'
                RttMs       = if ($null -ne $lastRtt) { "$lastRtt ms" } else { '-' }
                Status      = 'Below 1200'
                Notes       = '64B passed but 1172B failed; extreme encapsulation or rate limiting'
            }
        }

        # Step 4: Binary search payload 1172..1471 (<= 9 probes)
        $low = 1172
        $high = 1471
        while ($low -lt $high) {
            if ($null -ne $CancelState -and $CancelState.CancelRequested) { break }
            $mid = [int][Math]::Ceiling(($low + $high) / 2.0)
            $rMid = & $sendDfProbe $mid $TimeoutMs
            $passed = ($rMid.Status -eq [System.Net.NetworkInformation.IPStatus]::Success)
            if (-not $passed -and $rMid.Status -eq [System.Net.NetworkInformation.IPStatus]::TimedOut) {
                $rMidRetry = & $sendDfProbe $mid $TimeoutMs
                $passed = ($rMidRetry.Status -eq [System.Net.NetworkInformation.IPStatus]::Success)
                if ($passed) { $rMid = $rMidRetry }
            }

            if ($passed) {
                $low = $mid
                $lastRtt = [int]$rMid.RoundtripTime
            } else {
                $high = $mid - 1
            }
        }

        $discoveredMtu = $low + 28
        $diff = $discoveredMtu - $CurrentNicMtu
        $diffStr = if ($diff -eq 0) { 'Match (0)' } elseif ($diff -gt 0) { "+$diff" } else { "$diff" }

        $statusLabel = 'Mismatch'
        $noteText = "Path drops frames above $discoveredMtu bytes while NIC MTU is $CurrentNicMtu"
        if ($discoveredMtu -eq $CurrentNicMtu) {
            if ($CurrentNicMtu -lt 1500) {
                $statusLabel = 'Capped by NIC'
                $noteText = "Local NIC MTU ($CurrentNicMtu) capped outgoing probe; use Sweep to test 1500"
            } else {
                $statusLabel = 'Match'
                $noteText = 'Path MTU matches NIC MTU'
            }
        } elseif ($discoveredMtu -gt $CurrentNicMtu) {
            $statusLabel = 'NIC Lower'
            $noteText = "Path supports $discoveredMtu bytes; NIC is set lower ($CurrentNicMtu)"
        }

        return [PSCustomObject]@{
            Target      = $Target
            ResolvedIP  = $ip
            MaxPayload  = "$low B"
            PathMtu     = $discoveredMtu
            PathMtuText = "$discoveredMtu"
            DiffText    = $diffStr
            Profile     = (Get-MtuProfileName -Mtu $discoveredMtu)
            RttMs       = if ($null -ne $lastRtt) { "$lastRtt ms" } else { '-' }
            Status      = $statusLabel
            Notes       = $noteText
        }
    } catch {
        return [PSCustomObject]@{
            Target      = $Target
            ResolvedIP  = $ip
            MaxPayload  = '-'
            PathMtu     = $null
            PathMtuText = 'Error'
            DiffText    = '-'
            Profile     = '-'
            RttMs       = '-'
            Status      = 'Probe Error'
            Notes       = $_.Exception.Message
        }
    } finally {
        $ping.Dispose()
    }
}

function Invoke-SingleHttpsProbe {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Url,

        [Parameter(Mandatory = $true)]
        [string]$Label,

        [int]$TimeoutMs = 6000,
        [int]$MaxDurationMs = 8000,
        [int]$ExpectedMinBytes = 0,
        [hashtable]$CancelState = $null
    )

    try {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor 3072 -bor 12288
    } catch {
        try {
            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor 3072
        } catch {
            Write-Verbose "TLS fallback skipped: $($_.Exception.Message)"
        }
    }

    $uri = [System.Uri]$Url
    $connGroup = "mtu_$([guid]::NewGuid().ToString('N'))"
    $request = [System.Net.HttpWebRequest]([System.Net.WebRequest]::Create($uri))
    $request.Method = 'GET'
    $request.KeepAlive = $false
    $request.ConnectionGroupName = $connGroup
    $request.AllowAutoRedirect = $true
    $request.Timeout = $TimeoutMs
    $request.ReadWriteTimeout = $TimeoutMs
    $request.UserAgent = 'Test-Mtu/1.0'

    $swTotal = [System.Diagnostics.Stopwatch]::StartNew()
    $response = $null
    $stream = $null

    try {
        $response = $request.GetResponse()
        $ttfbMs = [int]$swTotal.ElapsedMilliseconds
        $stream = $response.GetResponseStream()
        $buffer = New-Object byte[] 16384
        $totalBytes = 0L
        $stalled = $false

        while ($true) {
            if ($null -ne $CancelState -and $CancelState.CancelRequested) {
                $request.Abort()
                return [PSCustomObject]@{
                    Probe = $Label; Endpoint = $uri.Host; Status = 'Cancelled'; IsPassed = $false; IsStall = $false
                    LatencyMs = $ttfbMs; LatencyText = "$ttfbMs ms"; SizeKB = '-'; SpeedMbps = $null; SpeedText = '-'
                    Detail = 'Cancelled by user'
                }
            }
            if ($swTotal.ElapsedMilliseconds -ge $MaxDurationMs) {
                $stalled = $true
                $request.Abort()
                break
            }
            $read = $stream.Read($buffer, 0, $buffer.Length)
            if ($read -le 0) { break }
            $totalBytes += $read
        }

        $swTotal.Stop()
        $elapsedSec = [Math]::Max(0.001, $swTotal.Elapsed.TotalSeconds)
        $mbps = [Math]::Round(($totalBytes * 8.0) / ($elapsedSec * 1000000.0), 2)
        $sizeKb = [Math]::Round($totalBytes / 1024.0, 1)

        if ($stalled) {
            return [PSCustomObject]@{
                Probe = $Label; Endpoint = $uri.Host; Status = 'Stalled / Timeout'; IsPassed = $false; IsStall = $true
                LatencyMs = $ttfbMs; LatencyText = "$ttfbMs ms"; SizeKB = "$sizeKb KB"; SpeedMbps = $mbps; SpeedText = "$mbps Mbps"
                Detail = "Transfer stalled at $sizeKb KB after $MaxDurationMs ms (PMTUD blackhole signature)"
            }
        }

        if ($ExpectedMinBytes -gt 0 -and $totalBytes -lt $ExpectedMinBytes) {
            return [PSCustomObject]@{
                Probe = $Label; Endpoint = $uri.Host; Status = 'Truncated'; IsPassed = $false; IsStall = $true
                LatencyMs = $ttfbMs; LatencyText = "$ttfbMs ms"; SizeKB = "$sizeKb KB"; SpeedMbps = $mbps; SpeedText = "$mbps Mbps"
                Detail = "Received $totalBytes B (expected >= $ExpectedMinBytes B)"
            }
        }

        return [PSCustomObject]@{
            Probe = $Label; Endpoint = $uri.Host; Status = 'Pass'; IsPassed = $true; IsStall = $false
            LatencyMs = $ttfbMs; LatencyText = "$ttfbMs ms"; SizeKB = "$sizeKb KB"; SpeedMbps = $mbps; SpeedText = "$mbps Mbps"
            Detail = "HTTP $([int]$response.StatusCode) completed in $([int]$swTotal.ElapsedMilliseconds) ms"
        }
    } catch [System.Net.WebException] {
        $swTotal.Stop()
        $webEx = $_.Exception
        $wStatus = $webEx.Status
        $isStall = ($wStatus -eq [System.Net.WebExceptionStatus]::Timeout -or $wStatus -eq [System.Net.WebExceptionStatus]::ReceiveFailure)
        $statusLabel = switch ($wStatus) {
            'Timeout'               { 'Stalled / Timeout' }
            'ReceiveFailure'        { 'Stalled / Timeout' }
            'NameResolutionFailure' { 'DNS Failed' }
            'ConnectFailure'        { 'Connect Failed' }
            'ProtocolError'         { 'HTTP Error' }
            default                 { "Failed ($wStatus)" }
        }
        return [PSCustomObject]@{
            Probe = $Label; Endpoint = $uri.Host; Status = $statusLabel; IsPassed = $false; IsStall = $isStall
            LatencyMs = $null; LatencyText = '-'; SizeKB = '-'; SpeedMbps = $null; SpeedText = '-'
            Detail = $webEx.Message
        }
    } catch {
        $swTotal.Stop()
        return [PSCustomObject]@{
            Probe = $Label; Endpoint = $uri.Host; Status = 'Error'; IsPassed = $false; IsStall = $false
            LatencyMs = $null; LatencyText = '-'; SizeKB = '-'; SpeedMbps = $null; SpeedText = '-'
            Detail = $_.Exception.Message
        }
    } finally {
        if ($null -ne $stream) { try { $stream.Dispose() } catch { Write-Verbose $_.Exception.Message } }
        if ($null -ne $response) { try { $response.Close() } catch { Write-Verbose $_.Exception.Message } }
        try {
            $sp = [System.Net.ServicePointManager]::FindServicePoint($uri)
            if ($null -ne $sp) { $null = $sp.CloseConnectionGroup($connGroup) }
        } catch {
            Write-Verbose $_.Exception.Message
        }
    }
}

function Test-HttpsBlackhole {
    [CmdletBinding()]
    param(
        [hashtable]$CancelState = $null
    )

    $smallProbe = Invoke-SingleHttpsProbe -Url 'https://1.1.1.1/cdn-cgi/trace' -Label 'Small HTTPS Control' -TimeoutMs 6000 -MaxDurationMs 6000 -CancelState $CancelState
    $fastProbe  = Invoke-SingleHttpsProbe -Url 'https://fast.com/' -Label 'fast.com HTTPS' -TimeoutMs 6000 -MaxDurationMs 7000 -CancelState $CancelState
    $largeProbe = Invoke-SingleHttpsProbe -Url 'https://speed.cloudflare.com/__down?bytes=262144' -Label 'Large HTTPS (~250 KB)' -TimeoutMs 6000 -MaxDurationMs 8000 -ExpectedMinBytes 200000 -CancelState $CancelState

    $probes = @($smallProbe, $fastProbe, $largeProbe)
    $blackhole = ($smallProbe.IsPassed -and (-not $fastProbe.IsPassed -or -not $largeProbe.IsPassed) -and ($fastProbe.IsStall -or $largeProbe.IsStall))

    return [PSCustomObject]@{
        Probes            = $probes
        SmallPassed       = [bool]$smallProbe.IsPassed
        FastComPassed     = [bool]$fastProbe.IsPassed
        LargePassed       = [bool]$largeProbe.IsPassed
        BlackholeDetected = [bool]$blackhole
    }
}

function Resolve-MtuDiagnosis {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [int]$CurrentNicMtu,

        [Parameter(Mandatory = $true)]
        [array]$PathResults,

        [Parameter(Mandatory = $true)]
        [psobject]$HttpsSummary
    )

    $validMtus = @($PathResults | Where-Object { $null -ne $_.PathMtu -and $_.PathMtu -ge 1200 } | ForEach-Object { [int]$_.PathMtu })
    $minPathMtu = if ($validMtus.Count -gt 0) { ($validMtus | Measure-Object -Minimum).Minimum } else { $null }
    $allIcmpBlocked = ($PathResults.Count -gt 0 -and @($PathResults | Where-Object { $_.Status -ne 'ICMP Blocked' }).Count -eq 0)
    $anyBelow1200 = (@($PathResults | Where-Object { $_.Status -eq 'Below 1200' }).Count -gt 0)

    if (-not $HttpsSummary.SmallPassed) {
        return [PSCustomObject]@{
            Severity       = 'ERROR'
            Headline       = 'General Connectivity / TLS Failure'
            Detail         = 'Even the small HTTPS control request (1.1.1.1) failed. Check DNS, gateway, proxy, or internet connectivity before blaming MTU.'
            PathMtuText    = if ($null -ne $minPathMtu) { "$minPathMtu" } elseif ($allIcmpBlocked) { 'ICMP Blocked' } else { 'Unknown' }
            ProfileText    = if ($null -ne $minPathMtu) { Get-MtuProfileName -Mtu $minPathMtu } else { 'Check Network' }
            BlackholeText  = 'Control Failed'
            RecommendedMtu = $null
        }
    }

    if ($HttpsSummary.BlackholeDetected) {
        $recMtu = if ($null -ne $minPathMtu -and $minPathMtu -lt $CurrentNicMtu) { $minPathMtu } else { 1420 }
        $icmpNote = if ($allIcmpBlocked) {
            'ICMP probes were blocked along the path, but HTTPS large-frame traffic stalled.'
        } elseif ($null -ne $minPathMtu -and $minPathMtu -lt $CurrentNicMtu) {
            "ICMP Path MTU measured $minPathMtu bytes while NIC MTU is $CurrentNicMtu."
        } else {
            'Small HTTPS worked while fast.com / 250 KB payload stalled (classic silent PMTUD blackhole).'
        }
        return [PSCustomObject]@{
            Severity       = 'ERROR'
            Headline       = 'HTTPS Large-Frame PMTUD Blackhole Detected'
            Detail         = "$icmpNote Run Step-Test & Prove (Admin) to verify and apply a lower MTU (e.g. $recMtu or 1400)."
            PathMtuText    = if ($null -ne $minPathMtu) { "$minPathMtu" } elseif ($allIcmpBlocked) { 'ICMP Blocked' } else { "$CurrentNicMtu" }
            ProfileText    = Get-MtuProfileName -Mtu $recMtu
            BlackholeText  = 'BLACKHOLE DETECTED'
            RecommendedMtu = $recMtu
        }
    }

    if ($anyBelow1200 -or ($null -ne $minPathMtu -and $minPathMtu -lt $CurrentNicMtu)) {
        $targetMtu = if ($null -ne $minPathMtu) { $minPathMtu } else { 1280 }
        return [PSCustomObject]@{
            Severity       = 'WARN'
            Headline       = "Path MTU Mismatch (Path $targetMtu vs NIC $CurrentNicMtu)"
            Detail         = "Upstream path drops unfragmented packets larger than $targetMtu bytes ($(Get-MtuProfileName -Mtu $targetMtu)), while this NIC is set to $CurrentNicMtu."
            PathMtuText    = "$targetMtu"
            ProfileText    = Get-MtuProfileName -Mtu $targetMtu
            BlackholeText  = 'No Blackhole'
            RecommendedMtu = $targetMtu
        }
    }

    if ($allIcmpBlocked -and $HttpsSummary.FastComPassed -and $HttpsSummary.LargePassed) {
        return [PSCustomObject]@{
            Severity       = 'WARN'
            Headline       = 'ICMP Blocked, HTTPS Large-Frame Healthy'
            Detail         = 'All targets blocked ICMP Echo/DF probes, but small HTTPS, fast.com, and 250 KB bulk HTTPS completed cleanly with no PMTUD blackhole.'
            PathMtuText    = 'ICMP Blocked'
            ProfileText    = Get-MtuProfileName -Mtu $CurrentNicMtu
            BlackholeText  = 'Healthy (HTTPS OK)'
            RecommendedMtu = $CurrentNicMtu
        }
    }

    return [PSCustomObject]@{
        Severity       = 'OK'
        Headline       = "Healthy - Path MTU Matches NIC ($CurrentNicMtu)"
        Detail         = "Discovered Path MTU ($(if ($null -ne $minPathMtu) { $minPathMtu } else { $CurrentNicMtu }) bytes) and all HTTPS probes (including fast.com and 250 KB bulk transfer) passed cleanly."
        PathMtuText    = if ($null -ne $minPathMtu) { "$minPathMtu" } else { "$CurrentNicMtu" }
        ProfileText    = Get-MtuProfileName -Mtu $(if ($null -ne $minPathMtu) { $minPathMtu } else { $CurrentNicMtu })
        BlackholeText  = 'Healthy'
        RecommendedMtu = if ($null -ne $minPathMtu) { $minPathMtu } else { $CurrentNicMtu }
    }
}

function Set-AdapterMtu {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [int]$InterfaceIndex,

        [Parameter(Mandatory = $true)]
        [ValidateRange(576, 9000)]
        [int]$MtuBytes
    )

    if (-not $PSCmdlet.ShouldProcess("InterfaceIndex $InterfaceIndex", "Set NlMtuBytes to $MtuBytes")) {
        return $MtuBytes
    }

    Set-NetIPInterface -InterfaceIndex $InterfaceIndex -NlMtuBytes $MtuBytes -ErrorAction Stop
    try {
        $null = (& netsh.exe interface ipv4 delete destinationcache 2>&1)
    } catch {
        Write-Verbose "Destination cache flush warning: $($_.Exception.Message)"
    }
    $verify = Get-NetIPInterface -InterfaceIndex $InterfaceIndex -AddressFamily IPv4 -ErrorAction Stop
    if ($null -ne $verify.NlMtu -and [int]$verify.NlMtu -gt 0) {
        return [int]$verify.NlMtu
    }
    return [int]$verify.NlMtuBytes
}

function Format-DiagnosticSummaryText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [psobject]$Adapter,

        [Parameter(Mandatory = $false)]
        [Nullable[int]]$OriginalMtu,

        [Parameter(Mandatory = $false)]
        [psobject]$Diagnosis,

        [Parameter(Mandatory = $false)]
        [array]$PathResults = @(),

        [Parameter(Mandatory = $false)]
        [array]$HttpsResults = @(),

        [Parameter(Mandatory = $false)]
        [array]$SweepResults = @(),

        [Parameter(Mandatory = $false)]
        [string]$LogFilePath = ''
    )

    $sb = New-Object System.Text.StringBuilder
    $null = $sb.AppendLine('====================================================================')
    $null = $sb.AppendLine('PATH MTU & PMTUD BLACKHOLE DIAGNOSTIC SUMMARY')
    $null = $sb.AppendLine('====================================================================')
    $null = $sb.AppendLine("Timestamp       : $(Get-Date -Format 'dd/MM/yy HH:mm:ss')")
    $null = $sb.AppendLine("Hostname        : $env:COMPUTERNAME")
    $null = $sb.AppendLine("Elevation       : $(if (Get-IsElevated) { 'Administrator' } else { 'Standard User' })")
    if ($null -ne $Adapter) {
        $null = $sb.AppendLine("Adapter         : $($Adapter.Name) (ifIndex $($Adapter.InterfaceIndex))")
        $null = $sb.AppendLine("Description     : $($Adapter.InterfaceDescription)")
        $null = $sb.AppendLine("IPv4 / Gateway  : $($Adapter.IPv4Address) -> $($Adapter.Gateway) ($($Adapter.LinkSpeed))")
        $null = $sb.AppendLine("Current NIC MTU : $($Adapter.CurrentMtu) bytes (Original Baseline: $OriginalMtu)")
    }
    if ($null -ne $Diagnosis) {
        $null = $sb.AppendLine('')
        $null = $sb.AppendLine("VERDICT         : $($Diagnosis.Headline)")
        $null = $sb.AppendLine("DETAILS         : $($Diagnosis.Detail)")
        if ($null -ne $Diagnosis.RecommendedMtu) {
            $null = $sb.AppendLine("RECOMMENDED MTU : $($Diagnosis.RecommendedMtu) ($(Get-MtuProfileName -Mtu $Diagnosis.RecommendedMtu))")
        }
    }
    if ($PathResults.Count -gt 0) {
        $null = $sb.AppendLine('')
        $null = $sb.AppendLine('--- Path MTU Discovery (ICMP DF) ---')
        foreach ($r in $PathResults) {
            $null = $sb.AppendLine(("  {0,-18} IP={1,-16} PathMTU={2,-12} Diff={3,-10} RTT={4,-8} Status={5} | {6}" -f $r.Target, $r.ResolvedIP, $r.PathMtuText, $r.DiffText, $r.RttMs, $r.Status, $r.Notes))
        }
    }
    if ($HttpsResults.Count -gt 0) {
        $null = $sb.AppendLine('')
        $null = $sb.AppendLine('--- HTTPS PMTUD Blackhole Check ---')
        foreach ($h in $HttpsResults) {
            $null = $sb.AppendLine(("  {0,-22} Host={1,-22} Status={2,-18} Latency={3,-8} Size={4,-10} Speed={5,-10} | {6}" -f $h.Probe, $h.Endpoint, $h.Status, $h.LatencyText, $h.SizeKB, $h.SpeedText, $h.Detail))
        }
    }
    if ($SweepResults.Count -gt 0) {
        $null = $sb.AppendLine('')
        $null = $sb.AppendLine('--- Step-Test & Prove Sweep ---')
        foreach ($s in $SweepResults) {
            $null = $sb.AppendLine(("  MTU={0,-5} ICMP={1,-12} fast.com={2,-12} 250KB={3,-12} RTT={4,-8} Speed={5,-10} | {6}" -f $s.TestedMtu, $s.IcmpStatus, $s.FastComStatus, $s.LargeStatus, $s.LatencyText, $s.SpeedText, $s.ResultNotes))
        }
    }
    $null = $sb.AppendLine('')
    $null = $sb.AppendLine("Log File        : $LogFilePath")
    $null = $sb.AppendLine('====================================================================')
    return $sb.ToString()
}

# -------------------------------------------------------------------------
# WPF XAML Definition (Uniform Obsidian Teal / Royal Blue + Figtree)
# -------------------------------------------------------------------------
$xamlString = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Path MTU Diagnostic Tool v1.0.0"
        WindowStartupLocation="Manual"
        ResizeMode="CanResize"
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
        <SolidColorBrush x:Key="BrushOkBorder" Color="#6634D399"/>
        <SolidColorBrush x:Key="BrushWarn" Color="#FBBF24"/>
        <SolidColorBrush x:Key="BrushWarnTint" Color="#24FBBF24"/>
        <SolidColorBrush x:Key="BrushWarnBorder" Color="#66FBBF24"/>
        <SolidColorBrush x:Key="BrushErr" Color="#F87171"/>
        <SolidColorBrush x:Key="BrushErrTint" Color="#26EF4444"/>
        <SolidColorBrush x:Key="BrushErrBorder" Color="#66EF4444"/>
        <SolidColorBrush x:Key="BrushGridHeaderBg" Color="#0B1528"/>
        <SolidColorBrush x:Key="BrushGridRowBg" Color="#091122"/>
        <SolidColorBrush x:Key="BrushGridAltRowBg" Color="#0C172B"/>
        <SolidColorBrush x:Key="BrushGridSelectedBg" Color="#1E3A5F"/>
        <SolidColorBrush x:Key="BrushGridLine" Color="#1A2B44"/>
        <SolidColorBrush x:Key="BrushDangerBg" Color="#26EF4444"/>
        <SolidColorBrush x:Key="BrushDangerHover" Color="#3CEF4444"/>
        <SolidColorBrush x:Key="BrushDangerBorder" Color="#66EF4444"/>
        <SolidColorBrush x:Key="BrushDangerFg" Color="#FCA5A5"/>

        <Style TargetType="ScrollBar">
            <Setter Property="Width" Value="9"/>
            <Setter Property="Background" Value="{DynamicResource BrushScrollTrack}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ScrollBar">
                        <Grid Background="{TemplateBinding Background}">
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

        <Style x:Key="PrimaryCtaStyle" TargetType="Button">
            <Setter Property="Height" Value="32"/>
            <Setter Property="Background" Value="{DynamicResource BrushAccent}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushAccentFg}"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Padding" Value="16,0"/>
            <Setter Property="FontSize" Value="12.5"/>
            <Setter Property="FontWeight" Value="Bold"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="BtnBorder" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="BtnBorder" Property="Background" Value="{DynamicResource BrushAccentHover}"/></Trigger>
                            <Trigger Property="IsPressed" Value="True"><Setter TargetName="BtnBorder" Property="Background" Value="{DynamicResource BrushAccentPressed}"/></Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="BtnBorder" Property="Background" Value="{DynamicResource BrushDisabledBg}"/>
                                <Setter Property="Foreground" Value="{DynamicResource BrushTextMuted}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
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
                            <Trigger Property="IsPressed" Value="True"><Setter TargetName="BtnBorder" Property="Background" Value="{DynamicResource BrushSecBtnPressed}"/></Trigger>
                            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="DangerBtnStyle" TargetType="Button">
            <Setter Property="Height" Value="32"/>
            <Setter Property="Background" Value="{DynamicResource BrushDangerBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushDangerFg}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushDangerBorder}"/>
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
                            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="BtnBorder" Property="Background" Value="{DynamicResource BrushDangerHover}"/></Trigger>
                            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.4"/></Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="TextBox">
            <Setter Property="Background" Value="{DynamicResource BrushInputBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushCardBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="9,5"/>
            <Setter Property="CaretBrush" Value="{DynamicResource BrushAccent}"/>
            <Setter Property="SelectionBrush" Value="{DynamicResource BrushAccent}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Border x:Name="Border" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6">
                            <ScrollViewer x:Name="PART_ContentHost" Margin="0"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsFocused" Value="True"><Setter TargetName="Border" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/></Trigger>
                            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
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
                            <Border x:Name="Box" Width="16" Height="16" CornerRadius="4" Background="{DynamicResource BrushInputBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" Margin="0,0,8,0" VerticalAlignment="Center">
                                <Path x:Name="CheckMark" Data="M 3,7.5 L 6.2,10.5 L 11.5,4" Stroke="{DynamicResource BrushAccentFg}" StrokeThickness="2" Visibility="Collapsed" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round"/>
                            </Border>
                            <ContentPresenter VerticalAlignment="Center"/>
                        </StackPanel>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource BrushAccent}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/>
                                <Setter TargetName="CheckMark" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/></Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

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
            <Setter Property="Padding" Value="10,4"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBox">
                        <Grid>
                            <ToggleButton x:Name="ToggleButton" Focusable="False" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}" ClickMode="Press">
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
                                            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="ComboBorder" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/></Trigger>
                                        </ControlTemplate.Triggers>
                                    </ControlTemplate>
                                </ToggleButton.Template>
                            </ToggleButton>
                            <ContentPresenter x:Name="ContentSite" IsHitTestVisible="False" Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}" Margin="10,4,28,4" VerticalAlignment="Center" HorizontalAlignment="Left"/>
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
            <Setter Property="IsReadOnly" Value="True"/>
            <Setter Property="AutoGenerateColumns" Value="False"/>
            <Setter Property="CanUserAddRows" Value="False"/>
            <Setter Property="SelectionMode" Value="Single"/>
        </Style>

        <Style TargetType="DataGridColumnHeader">
            <Setter Property="Background" Value="{DynamicResource BrushGridHeaderBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextMuted}"/>
            <Setter Property="Padding" Value="10,7"/>
            <Setter Property="FontWeight" Value="Bold"/>
            <Setter Property="FontSize" Value="11.5"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BrushCardBorder}"/>
            <Setter Property="BorderThickness" Value="0,0,0,1"/>
        </Style>

        <Style TargetType="DataGridRow">
            <Setter Property="Background" Value="{DynamicResource BrushGridRowBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextSecondary}"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource BrushAccentTint}"/></Trigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{DynamicResource BrushGridSelectedBg}"/>
                    <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style TargetType="DataGridCell">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Padding" Value="8,5"/>
            <Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=DataGridRow}}"/>
            <Style.Triggers>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="Transparent"/>
                    <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
                </Trigger>
            </Style.Triggers>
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
                            <Border Grid.Row="0" Background="{DynamicResource BrushChromeBar}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6,6,0,0">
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
                            <Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource BrushTextSecondary}"/></Trigger>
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
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <!-- Band 1: Tool-Only Header -->
        <Border Grid.Row="0" Background="{DynamicResource BrushChromeBar}" BorderBrush="{DynamicResource BrushHairline}" BorderThickness="0,0,0,1" Padding="20,12">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <StackPanel Grid.Column="0" Orientation="Horizontal" VerticalAlignment="Center">
                    <TextBlock Text="Path MTU Diagnostic Tool" FontSize="17" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextPrimary}" VerticalAlignment="Center"/>
                    <Border Margin="10,0,0,0" Background="{DynamicResource BrushAccentTint}" BorderBrush="{DynamicResource BrushAccentBorder}" BorderThickness="1" CornerRadius="4" Padding="8,2" VerticalAlignment="Center">
                        <TextBlock Text="v1.0.0" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource BrushAccent}"/>
                    </Border>
                </StackPanel>
                <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
                    <Border x:Name="BdgElevation" Background="{DynamicResource BrushWarnTint}" BorderBrush="{DynamicResource BrushWarnBorder}" BorderThickness="1" CornerRadius="6" Padding="10,5" Margin="0,0,8,0" VerticalAlignment="Center">
                        <TextBlock x:Name="TxtElevation" Text="Standard User" FontSize="11.5" FontWeight="SemiBold" Foreground="{DynamicResource BrushWarn}"/>
                    </Border>
                    <Button x:Name="BtnRelaunchAdmin" Style="{StaticResource SecondaryBtnStyle}" Content="Relaunch as Admin" Margin="0,0,8,0" ToolTip="Restart with Administrator rights to unlock NIC MTU Sweep and Apply controls"/>
                    <Button x:Name="BtnThemeToggle" Style="{StaticResource SecondaryBtnStyle}" ToolTip="Follows Windows system light/dark theme automatically; click to toggle.">
                        <TextBlock x:Name="TxtThemeLabel" Text="Theme: System (Dark)"/>
                    </Button>
                </StackPanel>
            </Grid>
        </Border>

        <!-- Band 2: Adapter Baseline Bar -->
        <Border Grid.Row="1" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushHairline}" BorderThickness="0,0,0,1" Padding="20,9">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBlock Grid.Column="0" Text="IPv4 Adapter:" VerticalAlignment="Center" FontSize="12" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,10,0"/>
                <ComboBox x:Name="CmbAdapter" Grid.Column="1" Height="30" DisplayMemberPath="DisplayLabel" Margin="0,0,8,0"/>
                <Button x:Name="BtnRefreshAdapters" Grid.Column="2" Style="{StaticResource SecondaryBtnStyle}" Content="Refresh" Height="30" Margin="0,0,14,0"/>
                <StackPanel Grid.Column="3" Orientation="Horizontal" VerticalAlignment="Center">
                    <TextBlock Text="Live MTU:" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" VerticalAlignment="Center" Margin="0,0,5,0"/>
                    <TextBlock x:Name="TxtLiveMtu" Text="-" FontFamily="Cascadia Mono, Consolas" FontSize="12.5" FontWeight="Bold" Foreground="{DynamicResource BrushAccent}" VerticalAlignment="Center" Margin="0,0,14,0"/>
                    <TextBlock Text="Original:" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" VerticalAlignment="Center" Margin="0,0,5,0"/>
                    <TextBlock x:Name="TxtOriginalMtu" Text="-" FontFamily="Cascadia Mono, Consolas" FontSize="12.5" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextPrimary}" VerticalAlignment="Center" Margin="0,0,14,0"/>
                    <TextBlock Text="Gateway:" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" VerticalAlignment="Center" Margin="0,0,5,0"/>
                    <TextBlock x:Name="TxtGateway" Text="-" FontFamily="Cascadia Mono, Consolas" FontSize="12" Foreground="{DynamicResource BrushTextSecondary}" VerticalAlignment="Center"/>
                </StackPanel>
            </Grid>
        </Border>

        <!-- Band 3: Flush Workspace -->
        <Grid Grid.Row="2" Margin="16,12,16,8">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
            </Grid.RowDefinitions>

            <!-- Verdict Banner Card -->
            <Border x:Name="BdrVerdict" Grid.Row="0" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Padding="14,10" Margin="0,0,0,10">
                <Grid>
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="Auto"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0" VerticalAlignment="Center" Margin="0,0,14,0">
                        <TextBlock x:Name="TxtVerdictTitle" Text="Ready to diagnose Path MTU &amp; HTTPS PMTUD blackholes" FontSize="14" FontWeight="Bold" Foreground="{DynamicResource BrushTextPrimary}"/>
                        <TextBlock x:Name="TxtVerdictDetail" Text="Select an active IPv4 adapter above and run Diagnostics. Standard users can run full ICMP + HTTPS checks without Administrator rights." FontSize="12" Foreground="{DynamicResource BrushTextSecondary}" Margin="0,3,0,0" TextWrapping="Wrap"/>
                    </StackPanel>
                    <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
                        <Border Background="{DynamicResource BrushInputBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="10,5" Margin="0,0,8,0">
                            <StackPanel>
                                <TextBlock Text="PATH MTU" FontSize="10" FontWeight="Bold" Foreground="{DynamicResource BrushTextMuted}"/>
                                <TextBlock x:Name="TxtChipPathMtu" Text="-" FontFamily="Cascadia Mono, Consolas" FontSize="13" FontWeight="Bold" Foreground="{DynamicResource BrushTextPrimary}"/>
                            </StackPanel>
                        </Border>
                        <Border Background="{DynamicResource BrushInputBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="10,5" Margin="0,0,8,0">
                            <StackPanel>
                                <TextBlock Text="PROFILE" FontSize="10" FontWeight="Bold" Foreground="{DynamicResource BrushTextMuted}"/>
                                <TextBlock x:Name="TxtChipProfile" Text="-" FontSize="12" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextPrimary}"/>
                            </StackPanel>
                        </Border>
                        <Border Background="{DynamicResource BrushInputBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="10,5">
                            <StackPanel>
                                <TextBlock Text="HTTPS CHECK" FontSize="10" FontWeight="Bold" Foreground="{DynamicResource BrushTextMuted}"/>
                                <TextBlock x:Name="TxtChipBlackhole" Text="Not Run" FontSize="12" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextPrimary}"/>
                            </StackPanel>
                        </Border>
                    </StackPanel>
                </Grid>
            </Border>

            <!-- Section Tabs -->
            <TabControl x:Name="MainTabs" Grid.Row="1">
                <!-- TAB 1: Diagnostics -->
                <TabItem Header="Diagnostics (Path MTU + HTTPS Blackhole)">
                    <Grid Margin="0,10,0,0">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="305"/>
                            <ColumnDefinition Width="12"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>

                        <!-- Left Controls & Reference -->
                        <Border Grid.Column="0" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Padding="14">
                            <Grid>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="*"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <TextBlock Grid.Row="0" Text="Probe Targets (ICMP DF)" FontSize="13.5" FontWeight="Bold" Foreground="{DynamicResource BrushTextPrimary}" Margin="0,0,0,8"/>

                                <StackPanel Grid.Row="1" Margin="0,0,0,10">
                                    <CheckBox x:Name="ChkTargetCloudflare" Content="1.1.1.1 (Cloudflare DNS)" IsChecked="True" Margin="0,0,0,6"/>
                                    <CheckBox x:Name="ChkTargetGoogle" Content="8.8.8.8 (Google DNS)" IsChecked="True" Margin="0,0,0,6"/>
                                    <CheckBox x:Name="ChkTargetFast" Content="fast.com (Netflix Speed)" IsChecked="True" Margin="0,0,0,10"/>
                                    <TextBlock Text="Custom Host / IPv4 (optional):" FontSize="11.5" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,0,4"/>
                                    <TextBox x:Name="TxtCustomTarget" Height="30" FontFamily="Cascadia Mono, Consolas" FontSize="12" VerticalContentAlignment="Center" ToolTip="Comma-separated hosts or IPv4 addresses (e.g. vpn.company.com, 9.9.9.9)"/>
                                </StackPanel>

                                <StackPanel Grid.Row="2" Margin="0,0,0,12">
                                    <Button x:Name="BtnRunDiagnostics" Style="{StaticResource PrimaryCtaStyle}" Content="Run Path MTU &amp; Blackhole Check" Height="34" Margin="0,0,0,8"/>
                                    <Button x:Name="BtnCancelDiagnostics" Style="{StaticResource SecondaryBtnStyle}" Content="Cancel Active Probe" Height="30" IsEnabled="False"/>
                                </StackPanel>

                                <Border Grid.Row="3" Background="{DynamicResource BrushInputBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="10" VerticalAlignment="Top">
                                    <StackPanel>
                                        <TextBlock Text="Common MTU Profiles" FontSize="11.5" FontWeight="Bold" Foreground="{DynamicResource BrushTextPrimary}" Margin="0,0,0,5"/>
                                        <TextBlock Text="1500  Standard Ethernet&#x0a;1492  PPPoE / DSL / FTTP&#x0a;1472  GRE Tunnel (28B overhead)&#x0a;1420  WireGuard VPN&#x0a;1400  IPSec / SSL VPN&#x0a;1280  IPv6 Minimum Safe Fallback" FontFamily="Cascadia Mono, Consolas" FontSize="11" Foreground="{DynamicResource BrushTextMuted}" LineHeight="17"/>
                                    </StackPanel>
                                </Border>

                                <TextBlock Grid.Row="4" Text="Tip: Binary search probes 1172-1472B payload (+28B IP/ICMP header) in &lt;1s." FontSize="11" Foreground="{DynamicResource BrushTextMuted}" TextWrapping="Wrap"/>
                            </Grid>
                        </Border>

                        <!-- Right Results Grids -->
                        <Grid Grid.Column="2">
                            <Grid.RowDefinitions>
                                <RowDefinition Height="1.1*"/>
                                <RowDefinition Height="10"/>
                                <RowDefinition Height="0.9*"/>
                            </Grid.RowDefinitions>

                            <!-- Path MTU DataGrid -->
                            <Border Grid.Row="0" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Padding="10">
                                <Grid>
                                    <Grid.RowDefinitions>
                                        <RowDefinition Height="Auto"/>
                                        <RowDefinition Height="*"/>
                                    </Grid.RowDefinitions>
                                    <TextBlock Grid.Row="0" Text="Exact Path MTU Discovery (ICMP Don't Fragment)" FontSize="13" FontWeight="Bold" Foreground="{DynamicResource BrushTextPrimary}" Margin="2,0,0,6"/>
                                    <DataGrid x:Name="DgPathResults" Grid.Row="1">
                                        <DataGrid.Columns>
                                            <DataGridTextColumn Header="Target" Binding="{Binding Target}" Width="110"/>
                                            <DataGridTextColumn Header="IPv4" Binding="{Binding ResolvedIP}" Width="115"/>
                                            <DataGridTextColumn Header="Payload" Binding="{Binding MaxPayload}" Width="75"/>
                                            <DataGridTextColumn Header="Path MTU" Binding="{Binding PathMtuText}" Width="80"/>
                                            <DataGridTextColumn Header="vs NIC" Binding="{Binding DiffText}" Width="80"/>
                                            <DataGridTextColumn Header="Profile" Binding="{Binding Profile}" Width="165"/>
                                            <DataGridTextColumn Header="RTT" Binding="{Binding RttMs}" Width="65"/>
                                            <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="95"/>
                                            <DataGridTextColumn Header="Notes" Binding="{Binding Notes}" Width="*"/>
                                        </DataGrid.Columns>
                                    </DataGrid>
                                </Grid>
                            </Border>

                            <!-- HTTPS Blackhole DataGrid -->
                            <Border Grid.Row="2" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Padding="10">
                                <Grid>
                                    <Grid.RowDefinitions>
                                        <RowDefinition Height="Auto"/>
                                        <RowDefinition Height="*"/>
                                    </Grid.RowDefinitions>
                                    <TextBlock Grid.Row="0" Text="HTTPS PMTUD Blackhole Check (Fresh TCP/TLS Connections - Works If ICMP Is Blocked)" FontSize="13" FontWeight="Bold" Foreground="{DynamicResource BrushTextPrimary}" Margin="2,0,0,6"/>
                                    <DataGrid x:Name="DgHttpsResults" Grid.Row="1">
                                        <DataGrid.Columns>
                                            <DataGridTextColumn Header="Probe" Binding="{Binding Probe}" Width="155"/>
                                            <DataGridTextColumn Header="Endpoint" Binding="{Binding Endpoint}" Width="165"/>
                                            <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="125"/>
                                            <DataGridTextColumn Header="TTFB" Binding="{Binding LatencyText}" Width="70"/>
                                            <DataGridTextColumn Header="Size" Binding="{Binding SizeKB}" Width="80"/>
                                            <DataGridTextColumn Header="Speed" Binding="{Binding SpeedText}" Width="85"/>
                                            <DataGridTextColumn Header="Detail" Binding="{Binding Detail}" Width="*"/>
                                        </DataGrid.Columns>
                                    </DataGrid>
                                </Grid>
                            </Border>
                        </Grid>
                    </Grid>
                </TabItem>

                <!-- TAB 2: Step-Test & Prove -->
                <TabItem Header="Step-Test &amp; Prove Best MTU (Admin)">
                    <Grid Margin="0,10,0,0">
                        <Grid.RowDefinitions>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="10"/>
                            <RowDefinition Height="*"/>
                        </Grid.RowDefinitions>

                        <Border Grid.Row="0" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Padding="14">
                            <Grid>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <!-- Admin Notice Banner (Visible only when Standard User) -->
                                <Border x:Name="BdrSweepAdminNotice" Grid.Row="0" Background="{DynamicResource BrushWarnTint}" BorderBrush="{DynamicResource BrushWarnBorder}" BorderThickness="1" CornerRadius="6" Padding="12,8" Margin="0,0,0,10">
                                    <Grid>
                                        <Grid.ColumnDefinitions>
                                            <ColumnDefinition Width="*"/>
                                            <ColumnDefinition Width="Auto"/>
                                        </Grid.ColumnDefinitions>
                                        <TextBlock Grid.Column="0" Text="Administrator privileges are required to temporarily test MTU values on the network adapter. All NIC modifications auto-revert on finish, error, or window close." Foreground="{DynamicResource BrushTextPrimary}" FontSize="12" VerticalAlignment="Center" TextWrapping="Wrap" Margin="0,0,12,0"/>
                                        <Button x:Name="BtnTabRelaunchAdmin" Grid.Column="1" Style="{StaticResource PrimaryCtaStyle}" Content="Relaunch as Admin" Height="30"/>
                                    </Grid>
                                </Border>

                                <!-- Sweep Controls -->
                                <Grid Grid.Row="1">
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="Auto"/>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="Auto"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBlock Grid.Column="0" Text="Candidate MTUs:" FontSize="12" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextMuted}" VerticalAlignment="Center" Margin="0,0,10,0"/>
                                    <TextBox x:Name="TxtCandidateMtus" Grid.Column="1" Height="32" FontFamily="Cascadia Mono, Consolas" FontSize="12" VerticalContentAlignment="Center" Text="1500, 1492, 1460, 1420, 1400, 1360, 1280" Margin="0,0,10,0"/>
                                    <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Center">
                                        <Button x:Name="BtnRunSweep" Style="{StaticResource PrimaryCtaStyle}" Content="Run MTU Sweep" Margin="0,0,8,0"/>
                                        <Button x:Name="BtnCancelSweep" Style="{StaticResource SecondaryBtnStyle}" Content="Cancel" Margin="0,0,8,0" IsEnabled="False"/>
                                        <Button x:Name="BtnApplyRecommended" Style="{StaticResource SecondaryBtnStyle}" Content="Apply Recommended MTU" Margin="0,0,8,0" IsEnabled="False"/>
                                        <Button x:Name="BtnRevertMtu" Style="{StaticResource DangerBtnStyle}" Content="Revert to Original MTU" IsEnabled="False"/>
                                    </StackPanel>
                                </Grid>
                            </Grid>
                        </Border>

                        <!-- Live Sweep Results Grid -->
                        <Border Grid.Row="2" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Padding="10">
                            <Grid>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="*"/>
                                </Grid.RowDefinitions>
                                <Grid Grid.Row="0" Margin="2,0,2,6">
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="Auto"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBlock Grid.Column="0" Text="Step-Test Sweep Results (Auto-Reverts NIC MTU Upon Completion)" FontSize="13" FontWeight="Bold" Foreground="{DynamicResource BrushTextPrimary}"/>
                                    <TextBlock x:Name="TxtSweepRecommendation" Grid.Column="1" Text="" FontSize="12" FontWeight="SemiBold" Foreground="{DynamicResource BrushAccent}" VerticalAlignment="Center"/>
                                </Grid>
                                <DataGrid x:Name="DgSweepResults" Grid.Row="1">
                                    <DataGrid.Columns>
                                        <DataGridTextColumn Header="MTU" Binding="{Binding TestedMtu}" Width="70"/>
                                        <DataGridTextColumn Header="Profile" Binding="{Binding Profile}" Width="170"/>
                                        <DataGridTextColumn Header="ICMP DF" Binding="{Binding IcmpStatus}" Width="105"/>
                                        <DataGridTextColumn Header="fast.com" Binding="{Binding FastComStatus}" Width="115"/>
                                        <DataGridTextColumn Header="250 KB HTTPS" Binding="{Binding LargeStatus}" Width="115"/>
                                        <DataGridTextColumn Header="TTFB" Binding="{Binding LatencyText}" Width="75"/>
                                        <DataGridTextColumn Header="Speed" Binding="{Binding SpeedText}" Width="90"/>
                                        <DataGridTextColumn Header="Result / Notes" Binding="{Binding ResultNotes}" Width="*"/>
                                    </DataGrid.Columns>
                                </DataGrid>
                            </Grid>
                        </Border>
                    </Grid>
                </TabItem>

                <!-- TAB 3: Activity Log -->
                <TabItem Header="Activity Log">
                    <Border Margin="0,10,0,0" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Padding="12">
                        <Grid>
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                            </Grid.RowDefinitions>
                            <Grid Grid.Row="0" Margin="0,0,0,8">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="Auto"/>
                                </Grid.ColumnDefinitions>
                                <TextBlock Grid.Column="0" Text="Diagnostic Console (Selectable Read-Only Output)" FontSize="13" FontWeight="Bold" Foreground="{DynamicResource BrushTextPrimary}" VerticalAlignment="Center"/>
                                <Button x:Name="BtnClearLogView" Grid.Column="1" Style="{StaticResource SecondaryBtnStyle}" Content="Clear View" Height="28"/>
                            </Grid>
                            <TextBox x:Name="TxtActivityLog" Grid.Row="1" IsReadOnly="True" AcceptsReturn="True" TextWrapping="NoWrap" FontFamily="Cascadia Mono, Consolas" FontSize="11.5" Background="{DynamicResource BrushLogBg}" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Padding="10"/>
                        </Grid>
                    </Border>
                </TabItem>
            </TabControl>
        </Grid>

        <!-- Progress Strip -->
        <Border Grid.Row="3" Padding="20,4,20,6">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="220"/>
                    <ColumnDefinition Width="12"/>
                    <ColumnDefinition Width="*"/>
                </Grid.ColumnDefinitions>
                <ProgressBar x:Name="PrgStatus" Grid.Column="0" Height="8" Minimum="0" Maximum="100" Value="0" Background="{DynamicResource BrushInputBg}" Foreground="{DynamicResource BrushAccent}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" VerticalAlignment="Center"/>
                <TextBlock x:Name="TxtProgressStatus" Grid.Column="2" Text="Idle" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
            </Grid>
        </Border>

        <!-- Band 4: Single-Row 2-Column Footer -->
        <Border Grid.Row="4" Background="{DynamicResource BrushChromeBar}" BorderBrush="{DynamicResource BrushHairline}" BorderThickness="0,1,0,0" Padding="20,10">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBlock x:Name="TxtFooterLogPath" Grid.Column="0" VerticalAlignment="Center" Foreground="{DynamicResource BrushTextMuted}" FontFamily="Cascadia Mono, Consolas" FontSize="11.5" TextTrimming="CharacterEllipsis" Margin="0,0,16,0" Text="Logs: C:\Logs\Test-Mtu\"/>
                <StackPanel Grid.Column="1" Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
                    <Button x:Name="BtnFooterRevert" Style="{StaticResource DangerBtnStyle}" Content="Revert to Original MTU" Margin="0,0,8,0" Visibility="Collapsed"/>
                    <Button x:Name="BtnOpenLogFolder" Style="{StaticResource SecondaryBtnStyle}" Content="Open Log Folder" Margin="0,0,8,0"/>
                    <Button x:Name="BtnCopySummary" Style="{StaticResource SecondaryBtnStyle}" Content="Copy Summary" Margin="0,0,8,0"/>
                    <Button x:Name="BtnClose" Style="{StaticResource SecondaryBtnStyle}" Content="Close"/>
                </StackPanel>
            </Grid>
        </Border>
    </Grid>
</Window>
'@

# -------------------------------------------------------------------------
# Parse XAML & Initialize Window
# -------------------------------------------------------------------------
$resolvedLogFile = Initialize-MtuLogPath
Write-MtuLog -Message "Path MTU Diagnostic Tool v1.0.0 started. Log file: $resolvedLogFile" -Level 'INFO'

[xml]$xamlXml = $xamlString
$reader = New-Object System.Xml.XmlNodeReader($xamlXml)
$window = [Windows.Markup.XamlReader]::Load($reader)
Initialize-StandardGuiWindow -Window $window

# Bind Controls via $Script:Ui
$Script:Ui = @{
    Window               = $window
    TxtThemeLabel        = $window.FindName('TxtThemeLabel')
    BtnThemeToggle       = $window.FindName('BtnThemeToggle')
    BdgElevation         = $window.FindName('BdgElevation')
    TxtElevation         = $window.FindName('TxtElevation')
    BtnRelaunchAdmin     = $window.FindName('BtnRelaunchAdmin')
    CmbAdapter           = $window.FindName('CmbAdapter')
    BtnRefreshAdapters   = $window.FindName('BtnRefreshAdapters')
    TxtLiveMtu           = $window.FindName('TxtLiveMtu')
    TxtOriginalMtu       = $window.FindName('TxtOriginalMtu')
    TxtGateway           = $window.FindName('TxtGateway')
    BdrVerdict           = $window.FindName('BdrVerdict')
    TxtVerdictTitle      = $window.FindName('TxtVerdictTitle')
    TxtVerdictDetail     = $window.FindName('TxtVerdictDetail')
    TxtChipPathMtu       = $window.FindName('TxtChipPathMtu')
    TxtChipProfile       = $window.FindName('TxtChipProfile')
    TxtChipBlackhole     = $window.FindName('TxtChipBlackhole')
    MainTabs             = $window.FindName('MainTabs')
    ChkTargetCloudflare  = $window.FindName('ChkTargetCloudflare')
    ChkTargetGoogle      = $window.FindName('ChkTargetGoogle')
    ChkTargetFast        = $window.FindName('ChkTargetFast')
    TxtCustomTarget      = $window.FindName('TxtCustomTarget')
    BtnRunDiagnostics    = $window.FindName('BtnRunDiagnostics')
    BtnCancelDiagnostics = $window.FindName('BtnCancelDiagnostics')
    DgPathResults        = $window.FindName('DgPathResults')
    DgHttpsResults       = $window.FindName('DgHttpsResults')
    BdrSweepAdminNotice  = $window.FindName('BdrSweepAdminNotice')
    BtnTabRelaunchAdmin  = $window.FindName('BtnTabRelaunchAdmin')
    TxtCandidateMtus     = $window.FindName('TxtCandidateMtus')
    BtnRunSweep          = $window.FindName('BtnRunSweep')
    BtnCancelSweep       = $window.FindName('BtnCancelSweep')
    BtnApplyRecommended  = $window.FindName('BtnApplyRecommended')
    BtnRevertMtu         = $window.FindName('BtnRevertMtu')
    TxtSweepRecommendation = $window.FindName('TxtSweepRecommendation')
    DgSweepResults       = $window.FindName('DgSweepResults')
    TxtActivityLog       = $window.FindName('TxtActivityLog')
    BtnClearLogView      = $window.FindName('BtnClearLogView')
    PrgStatus            = $window.FindName('PrgStatus')
    TxtProgressStatus    = $window.FindName('TxtProgressStatus')
    TxtFooterLogPath     = $window.FindName('TxtFooterLogPath')
    BtnFooterRevert      = $window.FindName('BtnFooterRevert')
    BtnOpenLogFolder     = $window.FindName('BtnOpenLogFolder')
    BtnCopySummary       = $window.FindName('BtnCopySummary')
    BtnClose             = $window.FindName('BtnClose')
}

$Script:Ui.TxtFooterLogPath.Text = "Logs: $resolvedLogFile"
if (-not [string]::IsNullOrWhiteSpace($CustomTarget)) {
    $Script:Ui.TxtCustomTarget.Text = $CustomTarget.Trim()
}

# Collections
$Script:PathCollection = New-Object System.Collections.ObjectModel.ObservableCollection[object]
$Script:HttpsCollection = New-Object System.Collections.ObjectModel.ObservableCollection[object]
$Script:SweepCollection = New-Object System.Collections.ObjectModel.ObservableCollection[object]
$Script:Ui.DgPathResults.ItemsSource = $Script:PathCollection
$Script:Ui.DgHttpsResults.ItemsSource = $Script:HttpsCollection
$Script:Ui.DgSweepResults.ItemsSource = $Script:SweepCollection

# Application State
$Script:AppState = @{
    IsAdmin               = (Get-IsElevated)
    IsDarkTheme           = (Get-SystemIsDarkTheme)
    IsSystemThemeAuto     = $true
    Adapters              = @()
    OriginalMtuMap        = @{}
    LastDiagnosis         = $null
    RecommendedSweepMtu   = $null
    MtuModifiedByApp      = $false
    UserExplicitlyApplied = $false
    ModifiedIfIndex       = 0
    ModifiedOriginalMtu   = 0
    IsBusy                = $false
    CancelState           = [hashtable]::Synchronized(@{ CancelRequested = $false })
    WorkerQueue           = [System.Collections.Concurrent.ConcurrentQueue[psobject]]::new()
    ActivePowerShell      = $null
    ActiveRunspace        = $null
    ActiveAsyncResult     = $null
}

# Apply Initial Theme & Elevation Chrome
Set-StandardGuiTheme -Window $Script:Ui.Window -IsDark $Script:AppState.IsDarkTheme -ThemeLabel $Script:Ui.TxtThemeLabel -IsSystemAuto $true

$Script:Ui.Window.Add_SourceInitialized({
    Set-StandardGuiTheme -Window $Script:Ui.Window -IsDark $Script:AppState.IsDarkTheme -ThemeLabel $Script:Ui.TxtThemeLabel -IsSystemAuto $Script:AppState.IsSystemThemeAuto
})

$userPrefHandler = [Microsoft.Win32.UserPreferenceChangedEventHandler]{
    param($SourceObj, $PrefArgs)
    $null = $SourceObj
    if ($PrefArgs.Category -eq [Microsoft.Win32.UserPreferenceCategory]::General -and $Script:AppState.IsSystemThemeAuto) {
        $Script:Ui.Window.Dispatcher.Invoke([Action]{
            $Script:AppState.IsDarkTheme = Get-SystemIsDarkTheme
            Set-StandardGuiTheme -Window $Script:Ui.Window -IsDark $Script:AppState.IsDarkTheme -ThemeLabel $Script:Ui.TxtThemeLabel -IsSystemAuto $true
        })
    }
}
[Microsoft.Win32.SystemEvents]::add_UserPreferenceChanged($userPrefHandler)

$Script:Ui.BtnThemeToggle.Add_Click({
    $Script:AppState.IsSystemThemeAuto = $false
    $Script:AppState.IsDarkTheme = -not $Script:AppState.IsDarkTheme
    Set-StandardGuiTheme -Window $Script:Ui.Window -IsDark $Script:AppState.IsDarkTheme -ThemeLabel $Script:Ui.TxtThemeLabel -IsSystemAuto $false
})

# -------------------------------------------------------------------------
# UI Helper Functions
# -------------------------------------------------------------------------
function Update-ElevationUi {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()

    if (-not $PSCmdlet.ShouldProcess('UI', 'Update elevation controls')) { return }

    if ($Script:AppState.IsAdmin) {
        $Script:Ui.TxtElevation.Text = 'Administrator'
        $Script:Ui.TxtElevation.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushOk')
        $Script:Ui.BdgElevation.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'BrushOkTint')
        $Script:Ui.BdgElevation.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'BrushOkBorder')
        $Script:Ui.BtnRelaunchAdmin.Visibility = [System.Windows.Visibility]::Collapsed
        $Script:Ui.BdrSweepAdminNotice.Visibility = [System.Windows.Visibility]::Collapsed
        $Script:Ui.TxtCandidateMtus.IsEnabled = $true
        $Script:Ui.BtnRunSweep.IsEnabled = (-not $Script:AppState.IsBusy)
    } else {
        $Script:Ui.TxtElevation.Text = 'Standard User'
        $Script:Ui.TxtElevation.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushWarn')
        $Script:Ui.BdgElevation.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'BrushWarnTint')
        $Script:Ui.BdgElevation.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'BrushWarnBorder')
        $Script:Ui.BtnRelaunchAdmin.Visibility = [System.Windows.Visibility]::Visible
        $Script:Ui.BdrSweepAdminNotice.Visibility = [System.Windows.Visibility]::Visible
        $Script:Ui.TxtCandidateMtus.IsEnabled = $false
        $Script:Ui.BtnRunSweep.IsEnabled = $false
        $Script:Ui.BtnApplyRecommended.IsEnabled = $false
        $Script:Ui.BtnRevertMtu.IsEnabled = $false
    }
}

function Update-AdapterMetricsUi {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()

    if (-not $PSCmdlet.ShouldProcess('UI', 'Update adapter metrics')) { return }

    $selected = $Script:Ui.CmbAdapter.SelectedItem
    if ($null -eq $selected) {
        $Script:Ui.TxtLiveMtu.Text = '-'
        $Script:Ui.TxtOriginalMtu.Text = '-'
        $Script:Ui.TxtGateway.Text = '-'
        $Script:Ui.BtnRevertMtu.IsEnabled = $false
        $Script:Ui.BtnFooterRevert.Visibility = [System.Windows.Visibility]::Collapsed
        return
    }

    $idx = [int]$selected.InterfaceIndex
    if (-not $Script:AppState.OriginalMtuMap.ContainsKey($idx)) {
        $Script:AppState.OriginalMtuMap[$idx] = [int]$selected.CurrentMtu
    }
    $origMtu = [int]$Script:AppState.OriginalMtuMap[$idx]

    $Script:Ui.TxtLiveMtu.Text = "$($selected.CurrentMtu)"
    $Script:Ui.TxtOriginalMtu.Text = "$origMtu"
    $Script:Ui.TxtGateway.Text = "$($selected.Gateway)"

    $differs = ($Script:AppState.IsAdmin -and ([int]$selected.CurrentMtu -ne $origMtu))
    $Script:Ui.BtnRevertMtu.IsEnabled = ($differs -and -not $Script:AppState.IsBusy)
    $Script:Ui.BtnFooterRevert.Visibility = if ($differs) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $Script:Ui.BtnFooterRevert.IsEnabled = ($differs -and -not $Script:AppState.IsBusy)
}

function Invoke-AdapterRefresh {
    [CmdletBinding()]
    param(
        [int]$PreferInterfaceIndex = 0
    )

    $prevIdx = if ($PreferInterfaceIndex -gt 0) {
        $PreferInterfaceIndex
    } elseif ($null -ne $Script:Ui.CmbAdapter.SelectedItem) {
        [int]$Script:Ui.CmbAdapter.SelectedItem.InterfaceIndex
    } else {
        0
    }

    try {
        $list = @(Get-ActiveIPv4Adapter)
        $Script:AppState.Adapters = $list
        $Script:Ui.CmbAdapter.ItemsSource = $list

        if ($list.Count -gt 0) {
            $match = $null
            if ($prevIdx -gt 0) {
                $match = $list | Where-Object { $_.InterfaceIndex -eq $prevIdx } | Select-Object -First 1
            }
            if ($null -ne $match) {
                $Script:Ui.CmbAdapter.SelectedItem = $match
            } else {
                $Script:Ui.CmbAdapter.SelectedIndex = 0
            }
            foreach ($nic in $list) {
                if (-not $Script:AppState.OriginalMtuMap.ContainsKey([int]$nic.InterfaceIndex)) {
                    $Script:AppState.OriginalMtuMap[[int]$nic.InterfaceIndex] = [int]$nic.CurrentMtu
                }
            }
            Write-MtuLog -Message "Enumerated $($list.Count) active IPv4 adapter(s). Selected: $($Script:Ui.CmbAdapter.SelectedItem.DisplayLabel)" -Level 'INFO'
        } else {
            Write-MtuLog -Message 'No active IPv4 adapters with an IP address were found.' -Level 'WARN'
        }
    } catch {
        Write-MtuLog -Message "Failed enumerating IPv4 adapters: $($_.Exception.Message)" -Level 'ERROR'
    }
    Update-AdapterMetricsUi
}

function Set-BusyUiState {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [bool]$IsBusy,

        [string]$Mode = 'Diagnostics'
    )

    if (-not $PSCmdlet.ShouldProcess('UI', 'Update busy state')) { return }

    $Script:AppState.IsBusy = $IsBusy
    $Script:Ui.CmbAdapter.IsEnabled = (-not $IsBusy)
    $Script:Ui.BtnRefreshAdapters.IsEnabled = (-not $IsBusy)
    $Script:Ui.BtnRunDiagnostics.IsEnabled = (-not $IsBusy)
    $Script:Ui.BtnCancelDiagnostics.IsEnabled = ($IsBusy -and $Mode -eq 'Diagnostics')
    $Script:Ui.BtnRunSweep.IsEnabled = ((-not $IsBusy) -and $Script:AppState.IsAdmin)
    $Script:Ui.BtnCancelSweep.IsEnabled = ($IsBusy -and $Mode -eq 'Sweep')
    $Script:Ui.TxtCandidateMtus.IsEnabled = ((-not $IsBusy) -and $Script:AppState.IsAdmin)

    $canApply = ((-not $IsBusy) -and $Script:AppState.IsAdmin -and ($null -ne $Script:AppState.RecommendedSweepMtu))
    $Script:Ui.BtnApplyRecommended.IsEnabled = $canApply
    Update-AdapterMetricsUi
}

function Set-VerdictBanner {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [psobject]$Diagnosis
    )

    if (-not $PSCmdlet.ShouldProcess('UI', 'Update verdict banner')) { return }

    $Script:AppState.LastDiagnosis = $Diagnosis
    $Script:Ui.TxtVerdictTitle.Text = $Diagnosis.Headline
    $Script:Ui.TxtVerdictDetail.Text = $Diagnosis.Detail
    $Script:Ui.TxtChipPathMtu.Text = $Diagnosis.PathMtuText
    $Script:Ui.TxtChipProfile.Text = $Diagnosis.ProfileText
    $Script:Ui.TxtChipBlackhole.Text = $Diagnosis.BlackholeText

    switch ($Diagnosis.Severity) {
        'OK' {
            $Script:Ui.BdrVerdict.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'BrushOkBorder')
            $Script:Ui.TxtVerdictTitle.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushOk')
        }
        'WARN' {
            $Script:Ui.BdrVerdict.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'BrushWarnBorder')
            $Script:Ui.TxtVerdictTitle.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushWarn')
        }
        default {
            $Script:Ui.BdrVerdict.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'BrushErrBorder')
            $Script:Ui.TxtVerdictTitle.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushErr')
        }
    }
}

function Invoke-AdminRelaunch {
    [CmdletBinding()]
    param()

    try {
        $scriptPath = Get-RelaunchScriptPath
        $selectedIdx = if ($null -ne $Script:Ui.CmbAdapter.SelectedItem) { [int]$Script:Ui.CmbAdapter.SelectedItem.InterfaceIndex } else { 0 }
        $argParts = @('-STA', '-ExecutionPolicy', 'Bypass', '-NoProfile', '-WindowStyle', 'Hidden', '-File', "`"$scriptPath`"")
        if ($selectedIdx -gt 0) { $argParts += @('-InterfaceIndex', "$selectedIdx") }
        $custom = $Script:Ui.TxtCustomTarget.Text.Trim().Replace('"', '')
        if (-not [string]::IsNullOrWhiteSpace($custom)) { $argParts += @('-CustomTarget', "`"$custom`"") }

        Write-MtuLog -Message "Relaunching elevated instance via UAC for InterfaceIndex=$selectedIdx..." -Level 'INFO'
        Start-Process -FilePath 'powershell.exe' -ArgumentList ($argParts -join ' ') -Verb RunAs | Out-Null
        $Script:Ui.Window.Close()
    } catch [System.ComponentModel.Win32Exception] {
        Write-MtuLog -Message 'UAC elevation cancelled by user.' -Level 'WARN'
        $Script:Ui.TxtProgressStatus.Text = 'UAC elevation cancelled.'
    } catch {
        Write-MtuLog -Message "Failed to relaunch as Administrator: $($_.Exception.Message)" -Level 'ERROR'
        [System.Windows.MessageBox]::Show("Unable to relaunch as Administrator:`r`n$($_.Exception.Message)", 'Elevation Error', 'OK', 'Error') | Out-Null
    }
}

function Invoke-MtuRevert {
    [CmdletBinding()]
    param(
        [int]$TargetInterfaceIndex,
        [int]$TargetMtu,
        [switch]$Silent
    )

    if (-not $Script:AppState.IsAdmin -or $TargetInterfaceIndex -le 0 -or $TargetMtu -le 0) { return $false }

    try {
        $verified = Set-AdapterMtu -InterfaceIndex $TargetInterfaceIndex -MtuBytes $TargetMtu -Confirm:$false
        $Script:AppState.MtuModifiedByApp = $false
        $Script:AppState.UserExplicitlyApplied = $false
        Clear-PendingRevertState -Confirm:$false
        Write-MtuLog -Message "Reverted InterfaceIndex=$TargetInterfaceIndex back to original MTU $verified." -Level 'SUCCESS'
        Invoke-AdapterRefresh -PreferInterfaceIndex $TargetInterfaceIndex
        if (-not $Silent) {
            $Script:Ui.TxtProgressStatus.Text = "Reverted adapter MTU to $verified."
        }
        return $true
    } catch {
        Write-MtuLog -Message "CRITICAL: Failed reverting InterfaceIndex=$TargetInterfaceIndex to MTU ${TargetMtu}: $($_.Exception.Message)" -Level 'ERROR'
        if (-not $Silent) {
            [System.Windows.MessageBox]::Show("Failed reverting MTU to ${TargetMtu}:`r`n$($_.Exception.Message)", 'Revert Error', 'OK', 'Error') | Out-Null
        }
        return $false
    }
}

# -------------------------------------------------------------------------
# Background Runspace Launcher & Queue Drainer
# -------------------------------------------------------------------------
function Get-WorkerInitialSessionState {
    [CmdletBinding()]
    param()

    $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $helperNames = @(
        'Get-MtuProfileName',
        'Resolve-IPv4HostAddress',
        'Test-IcmpPathMtu',
        'Invoke-SingleHttpsProbe',
        'Test-HttpsBlackhole',
        'Resolve-MtuDiagnosis',
        'Set-AdapterMtu'
    )
    foreach ($fnName in $helperNames) {
        $fnItem = Get-Item -Path "Function:\$fnName" -ErrorAction Stop
        $entry = New-Object System.Management.Automation.Runspaces.SessionStateFunctionEntry($fnName, $fnItem.Definition)
        $iss.Commands.Add($entry)
    }
    return $iss
}

function Stop-ActiveWorker {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [int]$TimeoutMs = 3000
    )

    if (-not $PSCmdlet.ShouldProcess('BackgroundWorker', 'Cancel and dispose')) { return }

    $Script:AppState.CancelState.CancelRequested = $true
    if ($null -ne $Script:AppState.ActivePowerShell -and $null -ne $Script:AppState.ActiveAsyncResult) {
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        while (-not $Script:AppState.ActiveAsyncResult.IsCompleted -and $sw.ElapsedMilliseconds -lt $TimeoutMs) {
            Start-Sleep -Milliseconds 100
        }
        if (-not $Script:AppState.ActiveAsyncResult.IsCompleted) {
            try { $Script:AppState.ActivePowerShell.Stop() } catch { Write-Verbose $_.Exception.Message }
        }
    }

    if ($null -ne $Script:AppState.ActivePowerShell) {
        try { $Script:AppState.ActivePowerShell.Dispose() } catch { Write-Verbose $_.Exception.Message }
        $Script:AppState.ActivePowerShell = $null
    }
    if ($null -ne $Script:AppState.ActiveRunspace) {
        try { $Script:AppState.ActiveRunspace.Close() } catch { Write-Verbose $_.Exception.Message }
        try { $Script:AppState.ActiveRunspace.Dispose() } catch { Write-Verbose $_.Exception.Message }
        $Script:AppState.ActiveRunspace = $null
    }
    $Script:AppState.ActiveAsyncResult = $null
}

$Script:UiTimer = New-Object System.Windows.Threading.DispatcherTimer
$Script:UiTimer.Interval = [TimeSpan]::FromMilliseconds(100)
$Script:UiTimer.Add_Tick({
    $drainedLog = $false
    $logMsg = $null
    while ($Script:PendingUiLogs.TryDequeue([ref]$logMsg)) {
        $Script:Ui.TxtActivityLog.AppendText($logMsg + [Environment]::NewLine)
        $drainedLog = $true
    }
    if ($drainedLog) {
        $Script:Ui.TxtActivityLog.ScrollToEnd()
    }

    $evt = $null
    while ($Script:AppState.WorkerQueue.TryDequeue([ref]$evt)) {
        switch ($evt.Type) {
            'Log' {
                Write-MtuLog -Message $evt.Message -Level $evt.Level
            }
            'Progress' {
                $Script:Ui.PrgStatus.Value = [double]$evt.Percent
                $Script:Ui.TxtProgressStatus.Text = [string]$evt.Status
            }
            'DiagRow' {
                $Script:PathCollection.Add($evt.Data)
            }
            'HttpsRow' {
                $Script:HttpsCollection.Add($evt.Data)
            }
            'Verdict' {
                Set-VerdictBanner -Diagnosis $evt.Data
                if ($null -ne $evt.Data.RecommendedMtu -and $Script:AppState.IsAdmin) {
                    $Script:AppState.RecommendedSweepMtu = [int]$evt.Data.RecommendedMtu
                    $Script:Ui.TxtSweepRecommendation.Text = "Diagnostic Hint: $($evt.Data.RecommendedMtu) ($(Get-MtuProfileName -Mtu $evt.Data.RecommendedMtu))"
                }
            }
            'SweepRow' {
                $Script:SweepCollection.Add($evt.Data)
            }
            'LiveMtuUpdate' {
                $Script:Ui.TxtLiveMtu.Text = "$($evt.Mtu)"
                $Script:AppState.MtuModifiedByApp = [bool]$evt.Modified
                $Script:Ui.BtnRevertMtu.IsEnabled = ($Script:AppState.IsAdmin -and [bool]$evt.Modified)
                $Script:Ui.BtnFooterRevert.Visibility = if ($Script:AppState.IsAdmin -and [bool]$evt.Modified) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
            }
            'SweepRecommendation' {
                $Script:AppState.RecommendedSweepMtu = $evt.Mtu
                if ($null -ne $evt.Mtu) {
                    $Script:Ui.TxtSweepRecommendation.Text = "Best Verified MTU: $($evt.Mtu) ($(Get-MtuProfileName -Mtu $evt.Mtu))"
                } else {
                    $Script:Ui.TxtSweepRecommendation.Text = 'No passing candidate MTU found.'
                }
            }
            'Done' {
                $mode = [string]$evt.Mode
                Stop-ActiveWorker -TimeoutMs 1500 -Confirm:$false
                Set-BusyUiState -IsBusy $false -Mode $mode
                if ($mode -eq 'Sweep') {
                    Invoke-AdapterRefresh -PreferInterfaceIndex ([int]$evt.InterfaceIndex)
                }
                if ($evt.Error) {
                    Write-MtuLog -Message "Worker error ($mode): $($evt.Error)" -Level 'ERROR'
                    $Script:Ui.TxtProgressStatus.Text = "Error: $($evt.Error)"
                }
            }
        }
    }
})
$Script:UiTimer.Start()

function Start-DiagnosticWorker {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()

    $selected = $Script:Ui.CmbAdapter.SelectedItem
    if ($null -eq $selected) {
        [System.Windows.MessageBox]::Show('No active IPv4 network adapter is selected.', 'No Adapter', 'OK', 'Warning') | Out-Null
        return
    }

    $targets = New-Object System.Collections.Generic.List[string]
    if ($Script:Ui.ChkTargetCloudflare.IsChecked) { $targets.Add('1.1.1.1') }
    if ($Script:Ui.ChkTargetGoogle.IsChecked)     { $targets.Add('8.8.8.8') }
    if ($Script:Ui.ChkTargetFast.IsChecked)       { $targets.Add('fast.com') }
    $customRaw = $Script:Ui.TxtCustomTarget.Text
    if (-not [string]::IsNullOrWhiteSpace($customRaw)) {
        foreach ($piece in ($customRaw -split '[,;\s]+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
            if (-not $targets.Contains($piece.Trim())) {
                $targets.Add($piece.Trim())
            }
        }
    }

    if ($targets.Count -eq 0) {
        [System.Windows.MessageBox]::Show('Select at least one target or enter a custom host/IP.', 'No Targets', 'OK', 'Warning') | Out-Null
        return
    }
    if (-not $PSCmdlet.ShouldProcess($selected.Name, 'Run Path MTU & HTTPS Blackhole Diagnostics')) { return }

    Stop-ActiveWorker -TimeoutMs 500 -Confirm:$false
    $Script:PathCollection.Clear()
    $Script:HttpsCollection.Clear()
    $Script:AppState.CancelState.CancelRequested = $false
    Set-BusyUiState -IsBusy $true -Mode 'Diagnostics'
    $Script:Ui.PrgStatus.Value = 5
    $Script:Ui.TxtProgressStatus.Text = 'Starting Path MTU discovery...'
    Write-MtuLog -Message "Starting Diagnostics on '$($selected.Name)' (MTU $($selected.CurrentMtu)) for targets: $($targets -join ', ')" -Level 'INFO'

    $iss = Get-WorkerInitialSessionState
    $rs = [runspacefactory]::CreateRunspace($iss)
    $rs.Open()
    $ps = [powershell]::Create()
    $ps.Runspace = $rs

    $workerScript = {
        param($TargetList, $CurrentNicMtu, $Queue, $CancelState)

        try {
            $pathResults = @()
            $totalSteps = $TargetList.Count + 3
            $step = 0

            foreach ($tgt in $TargetList) {
                if ($CancelState.CancelRequested) { break }
                $step++
                $pct = [int](($step / $totalSteps) * 100)
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Progress'; Percent = $pct; Status = "Probing Path MTU (ICMP DF) -> $tgt..." })
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Log'; Level = 'INFO'; Message = "ICMP DF binary search -> $tgt (NIC MTU $CurrentNicMtu)..." })

                $res = Test-IcmpPathMtu -Target $tgt -CurrentNicMtu $CurrentNicMtu -TimeoutMs 1200 -CancelState $CancelState
                $pathResults += $res
                $Queue.Enqueue([PSCustomObject]@{ Type = 'DiagRow'; Data = $res })
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Log'; Level = 'INFO'; Message = "  [$tgt] IP=$($res.ResolvedIP) PathMTU=$($res.PathMtuText) Status=$($res.Status) RTT=$($res.RttMs)" })
            }

            if (-not $CancelState.CancelRequested) {
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Progress'; Percent = 75; Status = 'Running HTTPS PMTUD Blackhole checks (1.1.1.1, fast.com, 250 KB)...' })
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Log'; Level = 'INFO'; Message = 'Running HTTPS PMTUD blackhole checks...' })

                $httpsSummary = Test-HttpsBlackhole -CancelState $CancelState
                foreach ($h in $httpsSummary.Probes) {
                    $Queue.Enqueue([PSCustomObject]@{ Type = 'HttpsRow'; Data = $h })
                    $lvl = if ($h.IsPassed) { 'SUCCESS' } elseif ($h.IsStall) { 'WARN' } else { 'ERROR' }
                    $Queue.Enqueue([PSCustomObject]@{ Type = 'Log'; Level = $lvl; Message = "  [$($h.Probe)] $($h.Status) | TTFB=$($h.LatencyText) | Size=$($h.SizeKB) | $($h.Detail)" })
                }

                $diag = Resolve-MtuDiagnosis -CurrentNicMtu $CurrentNicMtu -PathResults $pathResults -HttpsSummary $httpsSummary
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Verdict'; Data = $diag })
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Log'; Level = $(if ($diag.Severity -eq 'OK') { 'SUCCESS' } elseif ($diag.Severity -eq 'WARN') { 'WARN' } else { 'ERROR' }); Message = "Verdict: $($diag.Headline) - $($diag.Detail)" })
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Progress'; Percent = 100; Status = 'Diagnostics complete.' })
            } else {
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Progress'; Percent = 0; Status = 'Diagnostics cancelled.' })
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Log'; Level = 'WARN'; Message = 'Diagnostics cancelled by user.' })
            }

            $Queue.Enqueue([PSCustomObject]@{ Type = 'Done'; Mode = 'Diagnostics'; Error = $null })
        } catch {
            $Queue.Enqueue([PSCustomObject]@{ Type = 'Done'; Mode = 'Diagnostics'; Error = $_.Exception.Message })
        }
    }

    $null = $ps.AddScript($workerScript).
        AddArgument([string[]]$targets.ToArray()).
        AddArgument([int]$selected.CurrentMtu).
        AddArgument($Script:AppState.WorkerQueue).
        AddArgument($Script:AppState.CancelState)

    $Script:AppState.ActiveRunspace = $rs
    $Script:AppState.ActivePowerShell = $ps
    $Script:AppState.ActiveAsyncResult = $ps.BeginInvoke()
}

function Start-SweepWorker {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()

    if (-not $Script:AppState.IsAdmin) {
        [System.Windows.MessageBox]::Show('Administrator elevation is required to run MTU Sweep.', 'Admin Required', 'OK', 'Warning') | Out-Null
        return
    }

    $selected = $Script:Ui.CmbAdapter.SelectedItem
    if ($null -eq $selected) {
        [System.Windows.MessageBox]::Show('Select an active IPv4 adapter first.', 'No Adapter', 'OK', 'Warning') | Out-Null
        return
    }

    $ifIndex = [int]$selected.InterfaceIndex
    $origMtu = if ($Script:AppState.OriginalMtuMap.ContainsKey($ifIndex)) { [int]$Script:AppState.OriginalMtuMap[$ifIndex] } else { [int]$selected.CurrentMtu }

    $parsedCandidates = New-Object System.Collections.Generic.List[int]
    foreach ($token in ($Script:Ui.TxtCandidateMtus.Text -split '[,;\s]+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
        $num = 0
        if ([int]::TryParse($token.Trim(), [ref]$num) -and $num -ge 576 -and $num -le 1500) {
            if (-not $parsedCandidates.Contains($num)) { $parsedCandidates.Add($num) }
        }
    }
    if ($null -ne $Script:AppState.LastDiagnosis -and $null -ne $Script:AppState.LastDiagnosis.RecommendedMtu) {
        $diagMtu = [int]$Script:AppState.LastDiagnosis.RecommendedMtu
        if ($diagMtu -ge 576 -and $diagMtu -le 1500 -and -not $parsedCandidates.Contains($diagMtu)) {
            $parsedCandidates.Add($diagMtu)
        }
    }
    if (-not $parsedCandidates.Contains($origMtu)) { $parsedCandidates.Add($origMtu) }

    $candidateList = @($parsedCandidates | Sort-Object -Descending)
    if ($candidateList.Count -eq 0) {
        [System.Windows.MessageBox]::Show('Enter at least one valid candidate MTU between 576 and 1500.', 'Invalid Candidates', 'OK', 'Warning') | Out-Null
        return
    }

    if (-not $PSCmdlet.ShouldProcess($selected.Name, "Sweep MTUs ($($candidateList -join ', ')) with automatic revert to $origMtu")) { return }

    Stop-ActiveWorker -TimeoutMs 500 -Confirm:$false
    $Script:SweepCollection.Clear()
    $Script:AppState.RecommendedSweepMtu = $null
    $Script:AppState.UserExplicitlyApplied = $false
    $Script:AppState.ModifiedIfIndex = $ifIndex
    $Script:AppState.ModifiedOriginalMtu = $origMtu
    $Script:AppState.CancelState.CancelRequested = $false

    Save-PendingRevertState -TargetInterfaceIndex $ifIndex -AdapterName $selected.Name -OriginalMtu $origMtu
    Set-BusyUiState -IsBusy $true -Mode 'Sweep'
    $Script:Ui.PrgStatus.Value = 5
    $Script:Ui.TxtProgressStatus.Text = "Starting MTU sweep on $($selected.Name) (baseline $origMtu)..."
    Write-MtuLog -Message "Starting Admin MTU Sweep on '$($selected.Name)' (ifIndex=$ifIndex, OriginalMTU=$origMtu). Candidates: $($candidateList -join ', ')" -Level 'INFO'

    $iss = Get-WorkerInitialSessionState
    $rs = [runspacefactory]::CreateRunspace($iss)
    $rs.Open()
    $ps = [powershell]::Create()
    $ps.Runspace = $rs

    $sweepScript = {
        param($TargetIfIndex, $OriginalMtu, $CandidateMtus, $Queue, $CancelState)

        $bestPassingMtu = $null
        try {
            $total = $CandidateMtus.Count
            $idx = 0

            foreach ($mtu in $CandidateMtus) {
                if ($CancelState.CancelRequested) { break }
                $idx++
                $pct = [int](($idx / $total) * 95)
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Progress'; Percent = $pct; Status = "Testing MTU $mtu ($idx/$total) on ifIndex $TargetIfIndex..." })
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Log'; Level = 'INFO'; Message = "Sweep step $idx/$total -> Setting NlMtuBytes=$mtu..." })

                $applied = Set-AdapterMtu -InterfaceIndex $TargetIfIndex -MtuBytes $mtu -Confirm:$false
                $Queue.Enqueue([PSCustomObject]@{ Type = 'LiveMtuUpdate'; Mtu = $applied; Modified = ($applied -ne $OriginalMtu) })
                Start-Sleep -Milliseconds 400

                if ($CancelState.CancelRequested) { break }

                $icmpRes = Test-IcmpPathMtu -Target '1.1.1.1' -CurrentNicMtu $applied -TimeoutMs 1000 -CancelState $CancelState
                $icmpExactOk = ($null -ne $icmpRes.PathMtu -and $icmpRes.PathMtu -ge $applied)
                $icmpDisplay = if ($icmpRes.Status -eq 'ICMP Blocked') { 'Blocked' } elseif ($icmpExactOk) { "Pass ($applied)" } else { "Drop ($($icmpRes.PathMtuText))" }

                $fastRes = Invoke-SingleHttpsProbe -Url 'https://fast.com/' -Label 'fast.com' -TimeoutMs 5000 -MaxDurationMs 6000 -CancelState $CancelState
                $largeRes = Invoke-SingleHttpsProbe -Url 'https://speed.cloudflare.com/__down?bytes=262144' -Label '250 KB' -TimeoutMs 6000 -MaxDurationMs 7500 -ExpectedMinBytes 200000 -CancelState $CancelState

                $httpsOk = ($fastRes.IsPassed -and $largeRes.IsPassed)
                $note = if ($httpsOk -and ($icmpExactOk -or $icmpRes.Status -eq 'ICMP Blocked')) {
                    if ($null -eq $bestPassingMtu) { $bestPassingMtu = $mtu }
                    if ($mtu -eq $bestPassingMtu) { 'PASS (Highest Verified)' } else { 'PASS' }
                } elseif ($fastRes.IsStall -or $largeRes.IsStall) {
                    'FAIL - HTTPS stalled (MTU too high)'
                } else {
                    "FAIL - ICMP=$($icmpRes.Status), fast=$($fastRes.Status), 250KB=$($largeRes.Status)"
                }

                $row = [PSCustomObject]@{
                    TestedMtu     = $mtu
                    Profile       = (Get-MtuProfileName -Mtu $mtu)
                    IcmpStatus    = $icmpDisplay
                    FastComStatus = $fastRes.Status
                    LargeStatus   = $largeRes.Status
                    LatencyText   = $fastRes.LatencyText
                    SpeedText     = $largeRes.SpeedText
                    ResultNotes   = $note
                }
                $Queue.Enqueue([PSCustomObject]@{ Type = 'SweepRow'; Data = $row })
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Log'; Level = $(if ($note -like 'PASS*') { 'SUCCESS' } else { 'WARN' }); Message = "  MTU ${mtu}: ICMP=$icmpDisplay | fast.com=$($fastRes.Status) | 250KB=$($largeRes.Status) | Speed=$($largeRes.SpeedText) -> $note" })
            }

            $Queue.Enqueue([PSCustomObject]@{ Type = 'SweepRecommendation'; Mtu = $bestPassingMtu })
            $Queue.Enqueue([PSCustomObject]@{ Type = 'Progress'; Percent = 100; Status = "Sweep complete; reverting adapter back to original MTU $OriginalMtu..." })
            $Queue.Enqueue([PSCustomObject]@{ Type = 'Done'; Mode = 'Sweep'; InterfaceIndex = $TargetIfIndex; Error = $null })
        } catch {
            $Queue.Enqueue([PSCustomObject]@{ Type = 'Done'; Mode = 'Sweep'; InterfaceIndex = $TargetIfIndex; Error = $_.Exception.Message })
        } finally {
            try {
                $restored = Set-AdapterMtu -InterfaceIndex $TargetIfIndex -MtuBytes $OriginalMtu -Confirm:$false
                $Queue.Enqueue([PSCustomObject]@{ Type = 'LiveMtuUpdate'; Mtu = $restored; Modified = $false })
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Log'; Level = 'SUCCESS'; Message = "Auto-reverted InterfaceIndex=$TargetIfIndex back to original MTU $restored." })
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Progress'; Percent = 100; Status = "Sweep finished. Original MTU $restored restored safely." })
            } catch {
                $Queue.Enqueue([PSCustomObject]@{ Type = 'Log'; Level = 'ERROR'; Message = "Auto-revert failed: $($_.Exception.Message)" })
            }
        }
    }

    $null = $ps.AddScript($sweepScript).
        AddArgument($ifIndex).
        AddArgument($origMtu).
        AddArgument($candidateList).
        AddArgument($Script:AppState.WorkerQueue).
        AddArgument($Script:AppState.CancelState)

    $Script:AppState.ActiveRunspace = $rs
    $Script:AppState.ActivePowerShell = $ps
    $Script:AppState.ActiveAsyncResult = $ps.BeginInvoke()
}

# -------------------------------------------------------------------------
# Event Wiring
# -------------------------------------------------------------------------
$Script:Ui.CmbAdapter.Add_SelectionChanged({
    Update-AdapterMetricsUi
})

$Script:Ui.BtnRefreshAdapters.Add_Click({
    Invoke-AdapterRefresh
})

$Script:Ui.BtnRelaunchAdmin.Add_Click({ Invoke-AdminRelaunch })
$Script:Ui.BtnTabRelaunchAdmin.Add_Click({ Invoke-AdminRelaunch })

$Script:Ui.BtnRunDiagnostics.Add_Click({ Start-DiagnosticWorker -Confirm:$false })
$Script:Ui.BtnCancelDiagnostics.Add_Click({
    $Script:AppState.CancelState.CancelRequested = $true
    $Script:Ui.TxtProgressStatus.Text = 'Cancelling diagnostics...'
})

$Script:Ui.BtnRunSweep.Add_Click({
    Start-SweepWorker -Confirm:$false
})
$Script:Ui.BtnCancelSweep.Add_Click({
    $Script:AppState.CancelState.CancelRequested = $true
    $Script:Ui.TxtProgressStatus.Text = 'Cancelling sweep and reverting MTU...'
})

$Script:Ui.BtnApplyRecommended.Add_Click({
    if (-not $Script:AppState.IsAdmin -or $null -eq $Script:AppState.RecommendedSweepMtu) { return }
    $selected = $Script:Ui.CmbAdapter.SelectedItem
    if ($null -eq $selected) { return }

    $ifIndex = [int]$selected.InterfaceIndex
    $origMtu = if ($Script:AppState.OriginalMtuMap.ContainsKey($ifIndex)) { [int]$Script:AppState.OriginalMtuMap[$ifIndex] } else { [int]$selected.CurrentMtu }
    $recMtu = [int]$Script:AppState.RecommendedSweepMtu

    $answer = [System.Windows.MessageBox]::Show(
        "Apply verified MTU $recMtu ($(Get-MtuProfileName -Mtu $recMtu)) to '$($selected.Name)'?`r`n`r`nOriginal baseline MTU was $origMtu. You can still click 'Revert to Original MTU' afterwards.",
        'Confirm MTU Change',
        'YesNo',
        'Question'
    )
    if ($answer -ne 'Yes') { return }

    try {
        $verified = Set-AdapterMtu -InterfaceIndex $ifIndex -MtuBytes $recMtu -Confirm:$false
        $Script:AppState.UserExplicitlyApplied = $true
        $Script:AppState.MtuModifiedByApp = $false
        Clear-PendingRevertState -Confirm:$false
        Write-MtuLog -Message "Applied recommended MTU $verified to '$($selected.Name)' (Original baseline: $origMtu)." -Level 'SUCCESS'
        Invoke-AdapterRefresh -PreferInterfaceIndex $ifIndex
        $Script:Ui.TxtProgressStatus.Text = "Applied MTU $verified to $($selected.Name)."
    } catch {
        Write-MtuLog -Message "Failed applying MTU ${recMtu}: $($_.Exception.Message)" -Level 'ERROR'
        [System.Windows.MessageBox]::Show("Failed applying MTU ${recMtu}:`r`n$($_.Exception.Message)", 'Apply Failed', 'OK', 'Error') | Out-Null
    }
})

$revertClick = {
    $selected = $Script:Ui.CmbAdapter.SelectedItem
    if ($null -eq $selected) { return }
    $ifIndex = [int]$selected.InterfaceIndex
    $origMtu = if ($Script:AppState.OriginalMtuMap.ContainsKey($ifIndex)) { [int]$Script:AppState.OriginalMtuMap[$ifIndex] } else { [int]$selected.CurrentMtu }
    $null = Invoke-MtuRevert -TargetInterfaceIndex $ifIndex -TargetMtu $origMtu
}
$Script:Ui.BtnRevertMtu.Add_Click($revertClick)
$Script:Ui.BtnFooterRevert.Add_Click($revertClick)

$Script:Ui.BtnClearLogView.Add_Click({
    $Script:Ui.TxtActivityLog.Clear()
})

$Script:Ui.BtnOpenLogFolder.Add_Click({
    try {
        if (-not [string]::IsNullOrWhiteSpace($Script:LogDir) -and (Test-Path -Path $Script:LogDir)) {
            Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$($Script:LogDir)`""
        }
    } catch {
        Write-MtuLog -Message "Could not open log folder: $($_.Exception.Message)" -Level 'WARN'
    }
})

$Script:Ui.BtnCopySummary.Add_Click({
    $selected = $Script:Ui.CmbAdapter.SelectedItem
    $origMtu = if ($null -ne $selected -and $Script:AppState.OriginalMtuMap.ContainsKey([int]$selected.InterfaceIndex)) {
        [int]$Script:AppState.OriginalMtuMap[[int]$selected.InterfaceIndex]
    } elseif ($null -ne $selected) {
        [int]$selected.CurrentMtu
    } else {
        $null
    }

    $summary = Format-DiagnosticSummaryText `
        -Adapter $selected `
        -OriginalMtu $origMtu `
        -Diagnosis $Script:AppState.LastDiagnosis `
        -PathResults @($Script:PathCollection) `
        -HttpsResults @($Script:HttpsCollection) `
        -SweepResults @($Script:SweepCollection) `
        -LogFilePath $Script:LogFilePath

    try {
        [System.Windows.Clipboard]::SetText($summary)
        $Script:Ui.TxtProgressStatus.Text = 'Copied ticket-ready diagnostic summary to clipboard.'
        Write-MtuLog -Message 'Copied diagnostic summary to clipboard.' -Level 'INFO'
    } catch {
        Write-MtuLog -Message "Failed copying summary to clipboard: $($_.Exception.Message)" -Level 'ERROR'
    }
})

$Script:Ui.BtnClose.Add_Click({
    $Script:Ui.Window.Close()
})

$Script:Ui.Window.Add_Closing({
    $Script:UiTimer.Stop()
    Stop-ActiveWorker -TimeoutMs 3000 -Confirm:$false

    if ($Script:AppState.IsAdmin -and $Script:AppState.MtuModifiedByApp -and -not $Script:AppState.UserExplicitlyApplied) {
        if ($Script:AppState.ModifiedIfIndex -gt 0 -and $Script:AppState.ModifiedOriginalMtu -gt 0) {
            $null = Invoke-MtuRevert -TargetInterfaceIndex $Script:AppState.ModifiedIfIndex -TargetMtu $Script:AppState.ModifiedOriginalMtu -Silent
        }
    } elseif (-not $Script:AppState.MtuModifiedByApp) {
        Clear-PendingRevertState -Confirm:$false
    }
})

$Script:Ui.Window.Add_Closed({
    try {
        [Microsoft.Win32.SystemEvents]::remove_UserPreferenceChanged($userPrefHandler)
    } catch {
        Write-Verbose $_.Exception.Message
    }
})

# -------------------------------------------------------------------------
# Initial Load & Recovery Check
# -------------------------------------------------------------------------
Update-ElevationUi
Invoke-AdapterRefresh -PreferInterfaceIndex $InterfaceIndex

$pendingRevert = Get-PendingRevertState
if ($null -ne $pendingRevert) {
    $pendingIdx = [int]$pendingRevert.InterfaceIndex
    $pendingOrig = [int]$pendingRevert.OriginalMtu
    $liveMatch = $Script:AppState.Adapters | Where-Object { $_.InterfaceIndex -eq $pendingIdx } | Select-Object -First 1
    if ($null -ne $liveMatch -and [int]$liveMatch.CurrentMtu -ne $pendingOrig) {
        $Script:AppState.OriginalMtuMap[$pendingIdx] = $pendingOrig
        Update-AdapterMetricsUi
        Write-MtuLog -Message "Detected un-reverted prior sweep breadcrumb on '$($pendingRevert.AdapterName)' (Live=$($liveMatch.CurrentMtu), Original=$pendingOrig)." -Level 'WARN'
        if ($Script:AppState.IsAdmin) {
            $resp = [System.Windows.MessageBox]::Show(
                "A previous MTU sweep on '$($pendingRevert.AdapterName)' did not complete cleanly (current MTU is $($liveMatch.CurrentMtu); original was $pendingOrig).`r`n`r`nRevert back to $pendingOrig now?",
                'Recover Original MTU',
                'YesNo',
                'Warning'
            )
            if ($resp -eq 'Yes') {
                $null = Invoke-MtuRevert -TargetInterfaceIndex $pendingIdx -TargetMtu $pendingOrig
            }
        }
    } else {
        Clear-PendingRevertState -Confirm:$false
    }
}

$null = $Script:Ui.Window.ShowDialog()
