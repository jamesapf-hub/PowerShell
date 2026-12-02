<#
.SYNOPSIS
    Visual WPF GUI builder for isolated Microsoft Edge profile shortcuts with auto .ico conversion.

.DESCRIPTION
    Displays a dark-themed visual thumbnail grid of bundled default colored Microsoft Edge icons
    and supports uploading or dragging-and-dropping custom images (.png, .jpg, .jpeg, .bmp, .gif, .ico).
    Automatically converts non-ICO images into crisp multi-size .ico files (256, 64, 48, 32, and 16px)
    while preserving aspect ratio and transparency, creates isolated Edge user-data-dir profiles
    (or standard --profile-directory flags), and stamps a unique System.AppUserModel.ID onto each .lnk
    shortcut so Windows 11 allows all selected profiles to be pinned independently to the taskbar.

.PARAMETER OutputPath
    Root folder where Shortcuts\, Profiles\, and ConvertedIcons\ are created.
    Defaults to %LOCALAPPDATA%\EdgeProfiles.

.PARAMETER IconFolder
    Optional initial icon folder to load instead of the bundled .\assets default icon pack.

.EXAMPLE
    .\EdgeProfileBuilder.ps1
    Launches the interactive WPF GUI with the bundled 10-color Microsoft Edge icon pack.

.EXAMPLE
    .\EdgeProfileBuilder.ps1 -OutputPath "C:\EdgeProfiles"
    Launches the GUI with a custom output directory for profiles, icons, and shortcuts.

.NOTES
    Script Name   : EdgeProfileBuilder.ps1
    Author        : JP
    Version       : 1.0.0
    Created       : 25/11/26
    Last Modified : 25/11/26
    Log Path      : C:\Logs\EdgeProfileBuilder\EdgeProfileBuilder.log
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $false)]
    [string]$OutputPath = (Join-Path -Path $env:LOCALAPPDATA -ChildPath 'EdgeProfiles'),

    [Parameter(Mandatory = $false)]
    [string]$IconFolder = ''
)

$ErrorActionPreference = 'Stop'

$Script:RepoRawBaseUrl = 'https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Configuration/EdgeProfileBuilder'
$Script:CacheRoot = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'EdgeProfileBuilder\cache'

# ---------------------------------------------------------------------------
# 1. Enforce STA Threading for WPF (Supports Local & In-Memory irm | iex)
# ---------------------------------------------------------------------------
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    $relaunchPath = if ($PSScriptRoot -and $MyInvocation.MyCommand.Name) {
        Join-Path -Path $PSScriptRoot -ChildPath $MyInvocation.MyCommand.Name
    } elseif ($PSCommandPath) {
        $PSCommandPath
    } else {
        $null
    }

    if (-not $relaunchPath -or -not (Test-Path -Path $relaunchPath -PathType Leaf)) {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
        if (-not (Test-Path -Path $Script:CacheRoot)) {
            New-Item -Path $Script:CacheRoot -ItemType Directory -Force | Out-Null
        }
        $relaunchPath = Join-Path -Path $Script:CacheRoot -ChildPath 'EdgeProfileBuilder.ps1'
        Invoke-WebRequest -Uri "$($Script:RepoRawBaseUrl)/EdgeProfileBuilder.ps1" -OutFile $relaunchPath -UseBasicParsing
    }

    $argList = New-Object System.Collections.Generic.List[string]
    $argList.Add('-STA')
    $argList.Add('-ExecutionPolicy')
    $argList.Add('Bypass')
    $argList.Add('-NoProfile')
    $argList.Add('-File')
    $argList.Add("`"$relaunchPath`"")
    if ($PSBoundParameters.ContainsKey('OutputPath')) {
        $argList.Add('-OutputPath')
        $argList.Add("`"$OutputPath`"")
    }
    if ($PSBoundParameters.ContainsKey('IconFolder') -and -not [string]::IsNullOrWhiteSpace($IconFolder)) {
        $argList.Add('-IconFolder')
        $argList.Add("`"$IconFolder`"")
    }
    Start-Process -FilePath 'powershell.exe' -ArgumentList ($argList -join ' ')
    exit
}

function Initialize-RemoteAsset {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$CacheDir
    )
    [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12

    $assetsDir = Join-Path -Path $CacheDir -ChildPath 'assets'
    foreach ($dir in @($CacheDir, $assetsDir)) {
        if (-not (Test-Path -Path $dir)) {
            New-Item -Path $dir -ItemType Directory -Force | Out-Null
        }
    }

    $prevProgress = $ProgressPreference
    $ProgressPreference = 'SilentlyContinue'
    try {
        foreach ($coreFile in @('EdgeProfileEngine.psm1', 'EdgeProfileBuilder.xaml')) {
            $destFile = Join-Path -Path $CacheDir -ChildPath $coreFile
            $url = "$($Script:RepoRawBaseUrl)/$coreFile"
            try {
                Invoke-WebRequest -Uri $url -OutFile $destFile -UseBasicParsing -ErrorAction Stop
            } catch {
                if (-not (Test-Path -Path $destFile -PathType Leaf)) {
                    throw "Failed to download required component '$coreFile' from '$url': $($_.Exception.Message)"
                }
                Write-Warning "Using cached '$coreFile' because download failed: $($_.Exception.Message)"
            }
        }

        $defaultIcons = @(
            'Edge_Cobalt.png',
            'Edge_CyberNeon.png',
            'Edge_Gold.png',
            'Edge_Lime.png',
            'Edge_Magenta.png',
            'Edge_Orange.png',
            'Edge_Purple.png',
            'Edge_Rainbow.png',
            'Edge_Silver.png',
            'Edge_Teal.png'
        )
        foreach ($iconName in $defaultIcons) {
            $iconDest = Join-Path -Path $assetsDir -ChildPath $iconName
            if (-not (Test-Path -Path $iconDest -PathType Leaf)) {
                $iconUrl = "$($Script:RepoRawBaseUrl)/assets/$iconName"
                try {
                    Invoke-WebRequest -Uri $iconUrl -OutFile $iconDest -UseBasicParsing -ErrorAction Stop
                } catch {
                    Write-Warning "Could not download default icon '$iconName': $($_.Exception.Message)"
                }
            }
        }
    } finally {
        $ProgressPreference = $prevProgress
    }
}

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Drawing, System.Windows.Forms, System.Xaml

$localCandidate = if ($PSScriptRoot) {
    $PSScriptRoot
} elseif ($PSCommandPath) {
    Split-Path -Path $PSCommandPath -Parent
} else {
    $null
}

$hasLocalFiles = $localCandidate -and
    (Test-Path -Path (Join-Path -Path $localCandidate -ChildPath 'EdgeProfileEngine.psm1') -PathType Leaf) -and
    (Test-Path -Path (Join-Path -Path $localCandidate -ChildPath 'EdgeProfileBuilder.xaml') -PathType Leaf)

if ($hasLocalFiles) {
    $Script:ScriptRoot = $localCandidate
} else {
    $Script:ScriptRoot = $Script:CacheRoot
    Initialize-RemoteAsset -CacheDir $Script:ScriptRoot
}

$Script:DefaultAssetsDir = Join-Path -Path $Script:ScriptRoot -ChildPath 'assets'
$Script:XamlPath = Join-Path -Path $Script:ScriptRoot -ChildPath 'EdgeProfileBuilder.xaml'
$Script:EnginePath = Join-Path -Path $Script:ScriptRoot -ChildPath 'EdgeProfileEngine.psm1'
$Script:SupportedExtensions = @('.png', '.ico', '.jpg', '.jpeg', '.bmp', '.gif')
$Script:LogTextBox = $null

Remove-Module -Name 'EdgeProfileEngine' -ErrorAction SilentlyContinue
$engineSource = Get-Content -Path $Script:EnginePath -Raw -Encoding UTF8
$engineModule = New-Module -Name 'EdgeProfileEngine' -ScriptBlock ([scriptblock]::Create($engineSource))
Import-Module -ModuleInfo $engineModule -Force -Global | Out-Null

# ---------------------------------------------------------------------------
# 2. Diagnostic Logging (UK Format dd/MM/yy HH:mm:ss)
# ---------------------------------------------------------------------------
function Invoke-UiRefresh {
    [CmdletBinding()]
    param()
    if ([System.Windows.Application]::Current -or $null -ne $Script:LogTextBox) {
        $frame = New-Object System.Windows.Threading.DispatcherFrame
        [System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
            [System.Windows.Threading.DispatcherPriority]::Background,
            [Action[System.Windows.Threading.DispatcherFrame]]{ param($f) $f.Continue = $false },
            $frame
        ) | Out-Null
        [System.Windows.Threading.Dispatcher]::PushFrame($frame)
    }
}

function Write-ToolLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')][string]$Level = 'INFO'
    )
    $logDir = 'C:\Logs\EdgeProfileBuilder'
    if (-not (Test-Path -Path $logDir)) {
        try {
            New-Item -Path $logDir -ItemType Directory -Force -ErrorAction Stop | Out-Null
        } catch {
            $logDir = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'Logs\EdgeProfileBuilder'
            if (-not (Test-Path -Path $logDir)) {
                New-Item -Path $logDir -ItemType Directory -Force | Out-Null
            }
        }
    }

    $fileTimestamp = Get-Date -Format 'dd/MM/yy HH:mm:ss'
    $uiTimestamp = Get-Date -Format 'HH:mm:ss'
    $fileEntry = "[$fileTimestamp] [$Level] $Message"
    $uiEntry = "[$uiTimestamp] [$Level] $Message"

    try {
        Add-Content -Path (Join-Path -Path $logDir -ChildPath 'EdgeProfileBuilder.log') -Value $fileEntry -Encoding UTF8 -ErrorAction Stop
    } catch {
        Write-Verbose "Failed to append log entry: $($_.Exception.Message)"
    }

    if ($null -ne $Script:LogTextBox) {
        $Script:LogTextBox.AppendText("$uiEntry`r`n")
        $Script:LogTextBox.ScrollToEnd()
        Invoke-UiRefresh
    } else {
        Write-Verbose $fileEntry
    }
}

# ---------------------------------------------------------------------------
# 3. Painted Win11 Chrome, Theme Detection & WPF GUI Standardization
# ---------------------------------------------------------------------------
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
            BrushSecBtnPressed = '#0DFFFFFF'
            BrushScrollThumb   = '#26354D'
            BrushOk            = '#34D399'
            BrushErr           = '#F87171'
            BrushDangerBg      = '#26EF4444'
            BrushDangerHover   = '#45EF4444'
            BrushDangerBorder  = '#66EF4444'
            BrushDangerFg      = '#FCA5A5'
            BrushDangerHoverFg = '#FFFFFF'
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
            BrushSecBtnPressed = '#E2E8F0'
            BrushScrollThumb   = '#CBD5E1'
            BrushOk            = '#059669'
            BrushErr           = '#DC2626'
            BrushDangerBg      = '#FEE2E2'
            BrushDangerHover   = '#FECACA'
            BrushDangerBorder  = '#EF4444'
            BrushDangerFg      = '#B91C1C'
            BrushDangerHoverFg = '#7F1D1D'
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
        [System.Windows.Window]$Window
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
        try {
            $fontUri = ([System.Uri]($resolvedFontDir.TrimEnd('\') + '\')).AbsoluteUri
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
    $Window.Left   = [Math]::Round($workArea.Left + (($workArea.Width - $targetWidth) / 2))
    $Window.Top    = [Math]::Round($workArea.Top + (($workArea.Height - $targetHeight) / 2))
    $Window.MinWidth  = [Math]::Min(860, [int]$targetWidth)
    $Window.MinHeight = [Math]::Min(640, [int]$targetHeight)
    $Window.ResizeMode = 'CanResize'
}

function Show-EdgeProfileBuilderGui {
    [CmdletBinding()]
    param()

    if (-not (Test-Path -Path $Script:XamlPath -PathType Leaf)) {
        throw "UI definition not found: '$($Script:XamlPath)'."
    }

    $edgeExe = Get-EdgeExecutablePath
    [xml]$xamlDoc = Get-Content -Path $Script:XamlPath -Raw -Encoding UTF8
    $xmlReader = New-Object System.Xml.XmlNodeReader $xamlDoc
    $window = [Windows.Markup.XamlReader]::Load($xmlReader)

    Initialize-StandardGuiWindow -Window $window

    $btnThemeToggle = $window.FindName('BtnThemeToggle')
    $txtThemeLabel = $window.FindName('TxtThemeLabel')
    $txtSelectedBadge = $window.FindName('TxtSelectedBadge')
    $btnUploadIcons = $window.FindName('BtnUploadIcons')
    $btnLoadFolder = $window.FindName('BtnLoadFolder')
    $btnDefaultPack = $window.FindName('BtnDefaultPack')
    $btnSelectAll = $window.FindName('BtnSelectAll')
    $btnClearAll = $window.FindName('BtnClearAll')
    $dropZoneBorder = $window.FindName('DropZoneBorder')
    $icIcons = $window.FindName('IcIcons')
    $rbIsolated = $window.FindName('RbIsolated')
    $chkInPrivate = $window.FindName('ChkInPrivate')
    $chkDesktop = $window.FindName('ChkDesktop')
    $chkStartupUrl = $window.FindName('ChkStartupUrl')
    $pnlStartupUrlView = $window.FindName('PnlStartupUrlView')
    $bdrStartupUrlBadge = $window.FindName('BdrStartupUrlBadge')
    $txtStartupUrlDisplay = $window.FindName('TxtStartupUrlDisplay')
    $btnEditStartupUrl = $window.FindName('BtnEditStartupUrl')
    $pnlStartupUrlEdit = $window.FindName('PnlStartupUrlEdit')
    $txtStartupUrl = $window.FindName('TxtStartupUrl')
    $btnSaveStartupUrl = $window.FindName('BtnSaveStartupUrl')
    $txtOutputRoot = $window.FindName('TxtOutputRoot')
    $btnBrowseOutput = $window.FindName('BtnBrowseOutput')
    $txtLog = $window.FindName('TxtLog')
    $btnOpenShortcuts = $window.FindName('BtnOpenShortcuts')
    $btnGenerate = $window.FindName('BtnGenerate')

    $Script:LogTextBox = $txtLog
    $txtOutputRoot.Text = $OutputPath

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

    $cards = New-Object 'System.Collections.ObjectModel.ObservableCollection[EdgeIconCardItem]'
    $icIcons.ItemsSource = $cards

    $updateSummary = {
        $selectedCount = @($cards | Where-Object { $_.IsSelected }).Count
        $txtSelectedBadge.Text = "$selectedCount Selected"
        if ($selectedCount -gt 0) {
            $plural = if ($selectedCount -eq 1) { 'Profile & Shortcut' } else { 'Profiles & Shortcuts' }
            $btnGenerate.Content = "Generate $selectedCount $plural"
            $btnGenerate.IsEnabled = $true
        } else {
            $btnGenerate.Content = 'Generate Shortcuts'
            $btnGenerate.IsEnabled = $false
        }
    }

    $addIconCard = {
        param(
            [string]$FilePath,
            [bool]$IsUploaded,
            [bool]$SelectOnAdd
        )
        if (-not (Test-Path -Path $FilePath -PathType Leaf)) { return $false }
        $ext = [System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()
        if ($Script:SupportedExtensions -notcontains $ext) { return $false }

        $fullPath = [System.IO.Path]::GetFullPath($FilePath)
        $existing = $cards | Where-Object { $_.SourcePath -eq $fullPath } | Select-Object -First 1
        if ($null -ne $existing) {
            if ($SelectOnAdd) { $existing.IsSelected = $true }
            return $false
        }

        try {
            $thumb = New-ThumbnailBitmap -ImagePath $fullPath
            $fileName = [System.IO.Path]::GetFileName($fullPath)
            $card = New-Object EdgeIconCardItem
            $card.Id = [Guid]::NewGuid().ToString('N')
            $card.SourcePath = $fullPath
            $card.FileName = $fileName
            $card.ProfileName = Get-CleanProfileName -FileName $fileName
            $card.FormatBadge = if ($ext -eq '.ico') { 'ICO' } else { "$($ext.TrimStart('.').ToUpperInvariant()) -> ICO" }
            $card.SourceBadge = if ($IsUploaded) { 'UPLOADED' } else { 'DEFAULT PACK' }
            $card.IsUploaded = $IsUploaded
            $card.Thumbnail = $thumb
            $card.IsSelected = $SelectOnAdd
            $card.add_PropertyChanged({
                param($sender, $eventArgs)
                if ($eventArgs.PropertyName -eq 'IsSelected') {
                    & $updateSummary
                }
            })
            $cards.Add($card)
            return $true
        } catch {
            Write-ToolLog -Message "Skipped '$FilePath': $($_.Exception.Message)" -Level WARN
            return $false
        }
    }

    $loadFolderIntoGrid = {
        param(
            [string]$FolderPath,
            [bool]$AsUploaded,
            [bool]$KeepUploaded
        )
        if (-not (Test-Path -Path $FolderPath -PathType Container)) {
            Write-ToolLog -Message "Icon folder not found: '$FolderPath'." -Level WARN
            return
        }

        if ($KeepUploaded) {
            $toRemove = @($cards | Where-Object { -not $_.IsUploaded })
            foreach ($item in $toRemove) { [void]$cards.Remove($item) }
        } else {
            $cards.Clear()
        }

        $files = Get-ChildItem -Path $FolderPath -File |
            Where-Object { $Script:SupportedExtensions -contains $_.Extension.ToLowerInvariant() } |
            Sort-Object -Property @{ Expression = { if ($_.Extension.ToLowerInvariant() -eq '.ico') { 0 } else { 1 } } }, Name

        $added = 0
        foreach ($file in $files) {
            if (& $addIconCard -FilePath $file.FullName -IsUploaded $AsUploaded -SelectOnAdd $false) {
                $added++
            }
        }
        & $updateSummary
        Write-ToolLog -Message "Loaded $added icon(s) from '$FolderPath'." -Level INFO
    }

    $icIcons.AddHandler(
        [System.Windows.Controls.Primitives.ButtonBase]::ClickEvent,
        [System.Windows.RoutedEventHandler]{
            param($sender, $e)
            $btn = $e.OriginalSource -as [System.Windows.Controls.Button]
            if ($null -eq $btn -and ($e.OriginalSource -is [System.Windows.DependencyObject])) {
                $parent = [System.Windows.Media.VisualTreeHelper]::GetParent($e.OriginalSource)
                while ($null -ne $parent -and -not ($parent -is [System.Windows.Controls.Button])) {
                    $parent = [System.Windows.Media.VisualTreeHelper]::GetParent($parent)
                }
                $btn = $parent -as [System.Windows.Controls.Button]
            }
            if ($null -eq $btn -or [string]::IsNullOrWhiteSpace([string]$btn.Tag)) { return }

            $targetId = [string]$btn.Tag
            $targetCard = $cards | Where-Object { $_.Id -eq $targetId } | Select-Object -First 1
            if ($null -eq $targetCard) { return }

            if ($btn.Name -eq 'BtnRemoveCard') {
                [void]$cards.Remove($targetCard)
                & $updateSummary
                Write-ToolLog -Message "Removed uploaded icon '$($targetCard.ProfileName)'." -Level INFO
            } elseif ($btn.Name -eq 'BtnToggleCard') {
                $targetCard.IsSelected = -not $targetCard.IsSelected
            }
        }
    )

    $btnUploadIcons.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = 'Select Custom Icon Images'
        $dlg.Multiselect = $true
        $dlg.Filter = 'Image & Icon Files|*.png;*.ico;*.jpg;*.jpeg;*.bmp;*.gif|All Files|*.*'
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $addedCount = 0
            foreach ($fileName in $dlg.FileNames) {
                if (& $addIconCard -FilePath $fileName -IsUploaded $true -SelectOnAdd $true) {
                    $addedCount++
                }
            }
            & $updateSummary
            Write-ToolLog -Message "Added and ticked $addedCount custom icon(s)." -Level SUCCESS
        }
    })

    $btnLoadFolder.Add_Click({
        $folderDlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $folderDlg.Description = 'Select a folder containing .png, .jpg, or .ico files'
        $folderDlg.SelectedPath = if (Test-Path -Path $Script:DefaultAssetsDir) { $Script:DefaultAssetsDir } else { $Script:ScriptRoot }
        if ($folderDlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            & $loadFolderIntoGrid -FolderPath $folderDlg.SelectedPath -AsUploaded $true -KeepUploaded $true
        }
    })

    $btnDefaultPack.Add_Click({
        & $loadFolderIntoGrid -FolderPath $Script:DefaultAssetsDir -AsUploaded $false -KeepUploaded $true
    })

    $btnSelectAll.Add_Click({
        foreach ($item in $cards) { $item.IsSelected = $true }
        & $updateSummary
    })

    $btnClearAll.Add_Click({
        foreach ($item in $cards) { $item.IsSelected = $false }
        & $updateSummary
    })

    $Script:StartupUrlValue = 'https://www.google.com'

    $formatStartupUrl = {
        param([string]$RawUrl)
        $clean = ($RawUrl -replace '["'']', '').Trim()
        if ([string]::IsNullOrWhiteSpace($clean)) {
            return 'https://www.google.com'
        }
        if (-not ($clean -match '^(?i)(https?|edge|about):')) {
            $clean = "https://$clean"
        }
        return $clean
    }

    $enterStartupUrlEdit = {
        if (-not $chkStartupUrl.IsChecked) { return }
        $txtStartupUrl.Text = $Script:StartupUrlValue
        $pnlStartupUrlView.Visibility = [System.Windows.Visibility]::Collapsed
        $pnlStartupUrlEdit.Visibility = [System.Windows.Visibility]::Visible
        [void]$txtStartupUrl.Focus()
        $txtStartupUrl.SelectAll()
    }

    $commitStartupUrlEdit = {
        param([bool]$LogChange = $false)
        $normalized = & $formatStartupUrl $txtStartupUrl.Text
        $changed = ($normalized -ne $Script:StartupUrlValue)
        $Script:StartupUrlValue = $normalized
        $txtStartupUrlDisplay.Text = $normalized
        $txtStartupUrl.Text = $normalized
        $pnlStartupUrlEdit.Visibility = [System.Windows.Visibility]::Collapsed
        $pnlStartupUrlView.Visibility = [System.Windows.Visibility]::Visible
        if ($LogChange -and $changed) {
            Write-ToolLog -Message "Startup tab URL updated to '$normalized'." -Level INFO
        }
    }

    $syncStartupUrlEnabled = {
        $enabled = [bool]$chkStartupUrl.IsChecked
        $pnlStartupUrlView.IsEnabled = $enabled
        $pnlStartupUrlView.Opacity = if ($enabled) { 1.0 } else { 0.45 }
        $pnlStartupUrlEdit.IsEnabled = $enabled
        if (-not $enabled -and $pnlStartupUrlEdit.Visibility -eq [System.Windows.Visibility]::Visible) {
            & $commitStartupUrlEdit $false
        }
    }

    $chkStartupUrl.Add_Checked({ & $syncStartupUrlEnabled })
    $chkStartupUrl.Add_Unchecked({ & $syncStartupUrlEnabled })
    $btnEditStartupUrl.Add_Click({ & $enterStartupUrlEdit })
    $bdrStartupUrlBadge.Add_MouseLeftButtonDown({
        param($sender, $e)
        if ($e.ClickCount -eq 2) { & $enterStartupUrlEdit }
    })
    $btnSaveStartupUrl.Add_Click({ & $commitStartupUrlEdit $true })
    $txtStartupUrl.Add_KeyDown({
        param($sender, $e)
        if ($e.Key -eq [System.Windows.Input.Key]::Enter) {
            & $commitStartupUrlEdit $true
            $e.Handled = $true
        } elseif ($e.Key -eq [System.Windows.Input.Key]::Escape) {
            $txtStartupUrl.Text = $Script:StartupUrlValue
            $pnlStartupUrlEdit.Visibility = [System.Windows.Visibility]::Collapsed
            $pnlStartupUrlView.Visibility = [System.Windows.Visibility]::Visible
            $e.Handled = $true
        }
    })
    $txtStartupUrl.Add_LostKeyboardFocus({
        if (-not $btnSaveStartupUrl.IsMouseOver) {
            & $commitStartupUrlEdit $true
        }
    })
    & $syncStartupUrlEnabled

    $dropZoneBorder.Add_DragOver({
        param($sender, $e)
        if ($e.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)) {
            $e.Effects = [System.Windows.DragDropEffects]::Copy
        } else {
            $e.Effects = [System.Windows.DragDropEffects]::None
        }
        $e.Handled = $true
    })

    $dropZoneBorder.Add_Drop({
        param($sender, $e)
        if (-not $e.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)) { return }
        $dropped = $e.Data.GetData([System.Windows.DataFormats]::FileDrop)
        $addedCount = 0
        foreach ($pathItem in $dropped) {
            if (Test-Path -Path $pathItem -PathType Container) {
                $subFiles = Get-ChildItem -Path $pathItem -File | Where-Object { $Script:SupportedExtensions -contains $_.Extension.ToLowerInvariant() }
                foreach ($sf in $subFiles) {
                    if (& $addIconCard -FilePath $sf.FullName -IsUploaded $true -SelectOnAdd $true) { $addedCount++ }
                }
            } elseif (& $addIconCard -FilePath $pathItem -IsUploaded $true -SelectOnAdd $true) {
                $addedCount++
            }
        }
        & $updateSummary
        if ($addedCount -gt 0) {
            Write-ToolLog -Message "Dropped and ticked $addedCount icon(s)." -Level SUCCESS
        } else {
            Write-ToolLog -Message 'No new supported image files found in drop.' -Level WARN
        }
    })

    $btnBrowseOutput.Add_Click({
        $outDlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $outDlg.Description = 'Choose root folder for Shortcuts, Profiles, and ConvertedIcons'
        if (Test-Path -Path $txtOutputRoot.Text) {
            $outDlg.SelectedPath = $txtOutputRoot.Text
        }
        if ($outDlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtOutputRoot.Text = $outDlg.SelectedPath
        }
    })

    $btnOpenShortcuts.Add_Click({
        $shortcutsDir = Join-Path -Path $txtOutputRoot.Text.Trim() -ChildPath 'Shortcuts'
        if (-not (Test-Path -Path $shortcutsDir)) {
            New-Item -Path $shortcutsDir -ItemType Directory -Force | Out-Null
        }
        Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$shortcutsDir`""
    })

    $btnGenerate.Add_Click({
        $selectedCards = @($cards | Where-Object { $_.IsSelected })
        if ($selectedCards.Count -eq 0) {
            [System.Windows.MessageBox]::Show(
                'Please tick at least one icon in the grid.',
                'No Icons Selected',
                [System.Windows.MessageBoxButton]::OK,
                [System.Windows.MessageBoxImage]::Warning
            ) | Out-Null
            return
        }

        if (-not $edgeExe) {
            $edgeExe = Get-EdgeExecutablePath
            if (-not $edgeExe) {
                Write-ToolLog -Message 'Microsoft Edge (msedge.exe) was not found in Program Files.' -Level ERROR
                [System.Windows.MessageBox]::Show(
                    'Microsoft Edge (msedge.exe) could not be found on this computer.',
                    'Microsoft Edge Not Found',
                    [System.Windows.MessageBoxButton]::OK,
                    [System.Windows.MessageBoxImage]::Error
                ) | Out-Null
                return
            }
        }

        $outRoot = $txtOutputRoot.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($outRoot)) {
            $outRoot = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'EdgeProfiles'
            $txtOutputRoot.Text = $outRoot
        }

        $btnGenerate.IsEnabled = $false
        $usedSlugs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $createdCount = 0
        $profileIdx = 1

        try {
            Write-ToolLog -Message "Starting generation for $($selectedCards.Count) selected icon(s) into '$outRoot'..." -Level INFO
            foreach ($card in $selectedCards) {
                $displayName = if ([string]::IsNullOrWhiteSpace($card.ProfileName)) { $card.FileName } else { $card.ProfileName.Trim() }
                $baseSlug = Get-SafeFileSlug -Name $displayName
                $finalSlug = $baseSlug
                $suffix = 2
                while ($usedSlugs.Contains($finalSlug)) {
                    $finalSlug = "${baseSlug}_$suffix"
                    $suffix++
                }
                [void]$usedSlugs.Add($finalSlug)

                if ($finalSlug -ne $baseSlug) {
                    $displayName = "$displayName ($($suffix - 1))"
                    Write-ToolLog -Message "Duplicate name adjusted to '$displayName' [$finalSlug]." -Level WARN
                }

                if ($pnlStartupUrlEdit.Visibility -eq [System.Windows.Visibility]::Visible) {
                    & $commitStartupUrlEdit $true
                }
                $effectiveStartupUrl = if ($chkStartupUrl.IsChecked) { $Script:StartupUrlValue } else { '' }

                $result = New-EdgeProfileShortcut `
                    -EdgeExe $edgeExe `
                    -ProfileName $displayName `
                    -SafeSlug $finalSlug `
                    -SourceIconPath $card.SourcePath `
                    -OutputRoot $outRoot `
                    -IsolatedMode ([bool]$rbIsolated.IsChecked) `
                    -ProfileIndex $profileIdx `
                    -UseInPrivate ([bool]$chkInPrivate.IsChecked) `
                    -CopyToDesktop ([bool]$chkDesktop.IsChecked) `
                    -StartupUrl $effectiveStartupUrl

                if ($result.ConvertedFromImage) {
                    Write-ToolLog -Message "Converted '$($card.FileName)' -> '$($result.IconPath | Split-Path -Leaf)' (multi-size ICO)." -Level INFO
                }
                $urlNote = if (-not [string]::IsNullOrWhiteSpace($result.StartupUrl)) { " [Tab: $($result.StartupUrl)]" } else { '' }
                Write-ToolLog -Message "Created '$($result.ShortcutPath | Split-Path -Leaf)' [AppID: $($result.AppId)]$urlNote" -Level SUCCESS
                $createdCount++
                $profileIdx++
            }

            $shortcutsDir = Join-Path -Path $outRoot -ChildPath 'Shortcuts'
            Write-ToolLog -Message "Completed $createdCount profile shortcut(s) in '$shortcutsDir'." -Level SUCCESS
            Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$shortcutsDir`""
        } catch {
            Write-ToolLog -Message "Error generating shortcuts: $($_.Exception.Message)" -Level ERROR
            [System.Windows.MessageBox]::Show(
                "Failed while generating shortcuts:`r`n$($_.Exception.Message)",
                'Generation Error',
                [System.Windows.MessageBoxButton]::OK,
                [System.Windows.MessageBoxImage]::Error
            ) | Out-Null
        } finally {
            & $updateSummary
        }
    })

    if ($edgeExe) {
        Write-ToolLog -Message "Detected Microsoft Edge at '$edgeExe'." -Level INFO
    } else {
        Write-ToolLog -Message 'Microsoft Edge executable not detected yet; checked before generating.' -Level WARN
    }

    $initialSource = if (-not [string]::IsNullOrWhiteSpace($IconFolder)) { $IconFolder } else { $Script:DefaultAssetsDir }
    & $loadFolderIntoGrid -FolderPath $initialSource -AsUploaded $false -KeepUploaded $false

    [void]$window.ShowDialog()
}

if ($MyInvocation.InvocationName -ne '.') {
    try {
        Show-EdgeProfileBuilderGui
    } catch {
        Write-ToolLog -Message "Unhandled GUI error: $($_.Exception.Message)" -Level ERROR
        throw
    }
}
