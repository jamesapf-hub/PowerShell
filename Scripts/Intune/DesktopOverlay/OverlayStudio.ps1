<#
.SYNOPSIS
    IT Support Overlay Studio - Interactive Design & Intune Package Builder
.DESCRIPTION
    A self-contained Windows Forms studio allowing IT administrators to design,
    customize, preview live, and package the IT Support Desktop Overlay into a
    Microsoft Intune Win32 (.intunewin) deployment bundle. Supports both local
    repository execution and direct in-memory Fast Execute (irm | iex).
.PARAMETER NoGui
    Loads all embedded generator and Intune packaging functions without opening
    the WinForms designer window (intended for automated verification).
.EXAMPLE
    irm "https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Intune/DesktopOverlay/OverlayStudio.ps1" | iex
.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File .\OverlayStudio.ps1
.NOTES
    Script Name   : OverlayStudio.ps1
    Author        : JP
    Version       : 1.2.0
    Created       : 01/04/26
    Last Modified : 03/12/26
    Log Path      : C:\Logs\DesktopOverlay\OverlayStudio.log
#>
[CmdletBinding()]
param(
    [switch]$NoGui
)

$ErrorActionPreference = 'Stop'

# --- STA Threading Guard (Supports Local & In-Memory irm | iex) ---
if (-not $NoGui -and [System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    $relaunchPath = if ($PSScriptRoot -and $MyInvocation.MyCommand.Name) {
        Join-Path -Path $PSScriptRoot -ChildPath $MyInvocation.MyCommand.Name
    } elseif ($PSCommandPath) {
        $PSCommandPath
    } else {
        $null
    }

    if (-not $relaunchPath -or -not (Test-Path -Path $relaunchPath -PathType Leaf)) {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
        $cacheRoot = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'ITSupportOverlay'
        if (-not (Test-Path -Path $cacheRoot)) {
            $null = New-Item -Path $cacheRoot -ItemType Directory -Force
        }
        $relaunchPath = Join-Path -Path $cacheRoot -ChildPath 'OverlayStudio.ps1'
        Invoke-WebRequest -Uri 'https://raw.githubusercontent.com/jamesapf-hub/PowerShell/main/Scripts/Intune/DesktopOverlay/OverlayStudio.ps1' -OutFile $relaunchPath -UseBasicParsing
    }

    Start-Process -FilePath 'powershell.exe' -ArgumentList "-STA -ExecutionPolicy Bypass -NoProfile -File `"$relaunchPath`""
    exit
}

# --- Resolve Runtime Context ---
$Script:RootPath = if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
    $PSScriptRoot
} elseif (-not [string]::IsNullOrWhiteSpace($PSCommandPath)) {
    Split-Path -Path $PSCommandPath -Parent
} elseif (-not [string]::IsNullOrWhiteSpace($MyInvocation.MyCommand.Path) -and ($MyInvocation.MyCommand.Path -notmatch '^iex')) {
    Split-Path -Path $MyInvocation.MyCommand.Path -Parent
} else {
    $null
}

$Script:IsLocalRepo = (-not [string]::IsNullOrWhiteSpace($Script:RootPath)) -and (
    Test-Path -Path (Join-Path -Path $Script:RootPath -ChildPath 'src\Start-ITOverlay.ps1') -PathType Leaf
)

$Script:DefaultOutputDir = if ($Script:IsLocalRepo) {
    Join-Path -Path $Script:RootPath -ChildPath 'output'
} else {
    $desktopDir = [Environment]::GetFolderPath('Desktop')
    if ([string]::IsNullOrWhiteSpace($desktopDir)) {
        $desktopDir = Join-Path -Path $env:USERPROFILE -ChildPath 'Desktop'
    }
    Join-Path -Path $desktopDir -ChildPath 'ITSupportOverlay-Intune'
}

# --- Logging & File Helpers ---
function Write-StudioLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [ValidateSet('INFO', 'WARN', 'ERROR')]
        [string]$Level = 'INFO'
    )

    $timeStamp = Get-Date -Format 'dd/MM/yy HH:mm:ss'
    $entry = "[$timeStamp] [$Level] [PID:$PID] $Message"

    $primaryLog  = 'C:\Logs\DesktopOverlay\OverlayStudio.log'
    $fallbackLog = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'Logs\DesktopOverlay\OverlayStudio.log'

    foreach ($candidate in @($primaryLog, $fallbackLog)) {
        try {
            $dir = Split-Path -Path $candidate -Parent
            if (-not (Test-Path -Path $dir)) {
                $null = New-Item -Path $dir -ItemType Directory -Force -ErrorAction Stop
            }
            Add-Content -Path $candidate -Value $entry -ErrorAction Stop
            break
        } catch {}
    }
}

function Write-Utf8NoBomFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$Content
    )

    $dir = Split-Path -Path $Path -Parent
    if (-not [string]::IsNullOrWhiteSpace($dir) -and -not (Test-Path -Path $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force -ErrorAction Stop
    }
    $utf8NoBom = [System.Text.UTF8Encoding]::new($false)
    [System.IO.File]::WriteAllText($Path, $Content, $utf8NoBom)
}

function ConvertTo-SingleQuotedLiteral {
    [CmdletBinding()]
    param(
        [AllowEmptyString()]
        [string]$Value = ''
    )

    if ($null -eq $Value) { $Value = '' }
    return "'" + ($Value -replace "'", "''") + "'"
}

function Convert-ColorToHex {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Drawing.Color]$Color
    )

    return ('#{0:X2}{1:X2}{2:X2}' -f $Color.R, $Color.G, $Color.B)
}

# --- Embedded Payload Script Generators ---
function Get-OverlayStartScriptContent {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary]$Config,

        [string]$BuildVersion = '1.0.0'
    )

    $titleLit       = ConvertTo-SingleQuotedLiteral -Value ([string]$Config['Title'])
    $phoneLit       = ConvertTo-SingleQuotedLiteral -Value ([string]$Config['Phone'])
    $emailLit       = ConvertTo-SingleQuotedLiteral -Value ([string]$Config['Email'])
    $hoursLit       = ConvertTo-SingleQuotedLiteral -Value ([string]$Config['Hours'])
    $orderLit       = ConvertTo-SingleQuotedLiteral -Value ([string]$Config['FieldOrder'])
    $posLit         = ConvertTo-SingleQuotedLiteral -Value ([string]$Config['Position'])
    $sizeLit        = ConvertTo-SingleQuotedLiteral -Value ([string]$Config['Size'])
    $fontLit        = ConvertTo-SingleQuotedLiteral -Value ([string]$Config['FontFamily'])
    $alwaysOnTopStr = if ([bool]$Config['AlwaysOnTop']) { '$true' } else { '$false' }
    $opacityVal     = [Math]::Round([Math]::Min(1.0, [Math]::Max(0.60, [double]$Config['Opacity'])), 2)
    $opacityStr     = $opacityVal.ToString('0.##', [System.Globalization.CultureInfo]::InvariantCulture)

    $accentHex = if ($Config['AccentColor'] -is [System.Drawing.Color]) {
        Convert-ColorToHex -Color $Config['AccentColor']
    } else {
        '#0EA5E9'
    }
    $bgHex = if ($Config['BgColor'] -is [System.Drawing.Color]) {
        Convert-ColorToHex -Color $Config['BgColor']
    } else {
        '#1A202C'
    }
    $textHex = if ($Config['TextColor'] -is [System.Drawing.Color]) {
        Convert-ColorToHex -Color $Config['TextColor']
    } else {
        '#F1F5F9'
    }

    $showHostStr   = if ([bool]$Config['ShowHost'])   { '$true' } else { '$false' }
    $showUserStr   = if ([bool]$Config['ShowUser'])   { '$true' } else { '$false' }
    $showIPStr     = if ([bool]$Config['ShowIP'])     { '$true' } else { '$false' }
    $showSerialStr = if ([bool]$Config['ShowSerial']) { '$true' } else { '$false' }
    $versionLit    = ConvertTo-SingleQuotedLiteral -Value $BuildVersion

    $headerBlock = @"
<#
.SYNOPSIS
    Enterprise Desktop Overlay - IT Support Helpdesk Info
.DESCRIPTION
    Renders a non-interactive, click-through desktop overlay displaying
    IT support contact details and system diagnostic information.
    Attaches to the Desktop Background layer (behind application windows).
.NOTES
    Script Name   : Start-ITOverlay.ps1
    Author        : JP
    Version       : 1.2.0
    Log Path      : C:\Logs\DesktopOverlay\Overlay.log
#>

param(
    [string]`$Title = $titleLit,
    [string]`$SupportPhone = $phoneLit,
    [string]`$SupportEmail = $emailLit,
    [string]`$SupportHours = $hoursLit,
    [ValidateSet("PhoneFirst", "EmailFirst")][string]`$FieldOrder = $orderLit,
    [ValidateSet("BottomRight", "TopRight", "BottomLeft", "TopLeft")][string]`$Position = $posLit,
    [ValidateSet("Small", "Medium", "Large")][string]`$Size = $sizeLit,
    [string]`$FontFamily = $fontLit,
    [switch]`$AlwaysOnTop = $alwaysOnTopStr,
    [double]`$Opacity = $opacityStr,
    [string]`$AccentColorHex = "$accentHex",
    [string]`$BgColorHex = "$bgHex",
    [string]`$TextColorHex = "$textHex",
    `$ShowHost = $showHostStr,
    `$ShowUser = $showUserStr,
    `$ShowIP = $showIPStr,
    `$ShowSerial = $showSerialStr,
    [string]`$BuildVersion = $versionLit,
    [string]`$LogPath = "C:\Logs\DesktopOverlay\Overlay.log"
)
"@

    $bodyBlock = @'

# Convert boolean parameters flexibly
function Convert-ToBool ($val) {
    if ($val -is [bool]) { return $val }
    if ($val -eq 1 -or $val -eq "1" -or $val.ToString().ToLower() -eq "true") { return $true }
    return $false
}

$ShowHost   = Convert-ToBool $ShowHost
$ShowUser   = Convert-ToBool $ShowUser
$ShowIP     = Convert-ToBool $ShowIP
$ShowSerial = Convert-ToBool $ShowSerial

# --- Logging Helper ---
function Write-Log {
    param(
        [string]$Message,
        [ValidateSet("INFO", "WARN", "ERROR")][string]$Level = "INFO"
    )
    $TimeStamp = Get-Date -Format "dd/MM/yy HH:mm:ss"
    $FormattedMessage = "[$TimeStamp] [$Level] [PID:$PID] $Message"

    switch ($Level) {
        "ERROR" { Write-Host $FormattedMessage -ForegroundColor Red }
        "WARN"  { Write-Host $FormattedMessage -ForegroundColor Yellow }
        default { Write-Host $FormattedMessage -ForegroundColor Cyan }
    }

    try {
        $TargetFile = $LogPath
        $LogDir = Split-Path -Path $TargetFile -Parent
        if (-not (Test-Path -Path $LogDir)) {
            $null = New-Item -Path $LogDir -ItemType Directory -Force -ErrorAction Stop
        }
        Add-Content -Path $TargetFile -Value $FormattedMessage -ErrorAction Stop
    } catch {
        try {
            $Fallback = "$env:TEMP\ITSupportOverlay.log"
            Add-Content -Path $Fallback -Value $FormattedMessage -ErrorAction Stop
        } catch {}
    }
}

Write-Log "--- Starting IT Support Desktop Overlay (Position: $Position, Desktop Mode: $([bool](-not $AlwaysOnTop))) ---" "INFO"

# --- In-Memory Safety Guard ---
if ([string]::IsNullOrEmpty($MyInvocation.MyCommand.Path) -or $MyInvocation.MyCommand.Path -match "^iex") {
    Write-Log "In-memory execution (via iex / WebString) detected. Aborting." "ERROR"
    Write-Error "In-memory execution is not supported. Please download and extract the package locally."
    exit 1
}

# --- Load Windows Forms & Drawing Assemblies ---
try {
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    Add-Type -AssemblyName System.Drawing -ErrorAction Stop
} catch {
    Write-Log "Failed to load WinForms/Drawing assemblies: $_" "ERROR"
    exit 1
}

# --- High-DPI Awareness ---
if (-not ([System.Management.Automation.PSTypeName]'DpiHelper').Type) {
    $DpiSignature = @"
using System;
using System.Runtime.InteropServices;

public class DpiHelper {
    [DllImport("user32.dll")]
    public static extern bool SetProcessDPIAware();
}
"@
    try { Add-Type -TypeDefinition $DpiSignature -ErrorAction Stop } catch {}
}
try { [DpiHelper]::SetProcessDPIAware() | Out-Null } catch {}

# --- Win32 Interop for Desktop Attachment & Extended Window Styles ---
if (-not ([System.Management.Automation.PSTypeName]'Win32OverlayHelper').Type) {
    $Win32Signature = @"
using System;
using System.Runtime.InteropServices;

public class Win32OverlayHelper {
    [DllImport("user32.dll", SetLastError = true)]
    public static extern IntPtr FindWindow(string lpClassName, string lpWindowName);

    [DllImport("user32.dll")]
    public static extern IntPtr SetParent(IntPtr hWndChild, IntPtr hWndNewParent);

    [DllImport("user32.dll", SetLastError = true)]
    public static extern int GetWindowLong(IntPtr hWnd, int nIndex);

    [DllImport("user32.dll")]
    public static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);

    [DllImport("user32.dll")]
    public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
}
"@
    try {
        Add-Type -TypeDefinition $Win32Signature -ErrorAction Stop
    } catch {}
}

# --- System Information Helpers ---
function Get-PrimaryIPv4 {
    try {
        $ip = (Get-NetIPAddress -AddressFamily IPv4 -InterfaceAlias "Wi-Fi*", "Ethernet*" -ErrorAction Stop |
               Where-Object { $_.IPAddress -notlike "169.254*" -and $_.IPAddress -ne "127.0.0.1" } |
               Select-Object -First 1).IPAddress
        if ($ip) { return $ip }
    } catch {}
    return "127.0.0.1 (Sandbox/Local)"
}

function Get-SerialNumber {
    try {
        $sn = (Get-CimInstance -ClassName Win32_BIOS -ErrorAction Stop).SerialNumber
        if ($sn -and $sn.Trim() -ne "") { return $sn.Trim() }
    } catch {}
    return "Sandbox-VM"
}

function ConvertFrom-HexColor ([string]$hex, [System.Drawing.Color]$defaultColor) {
    try {
        return [System.Drawing.ColorTranslator]::FromHtml($hex)
    } catch {
        return $defaultColor
    }
}

$AccentColor = ConvertFrom-HexColor $AccentColorHex ([System.Drawing.Color]::FromArgb(14, 165, 233))
$BgColor     = ConvertFrom-HexColor $BgColorHex ([System.Drawing.Color]::FromArgb(26, 32, 44))
$TextColor   = ConvertFrom-HexColor $TextColorHex ([System.Drawing.Color]::FromArgb(241, 245, 249))

$ComputerName = $env:COMPUTERNAME
$UserName     = $env:USERNAME
$IPAddress    = Get-PrimaryIPv4
$SerialNumber = Get-SerialNumber

# --- UI Setup ---
try {
    $clampedOpacity = [Math]::Min(1.0, [Math]::Max(0.60, [double]$Opacity))
    $form = New-Object System.Windows.Forms.Form
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::None
    $form.StartPosition   = [System.Windows.Forms.FormStartPosition]::Manual
    $form.ShowInTaskbar   = $false
    $form.TopMost         = [bool]$AlwaysOnTop
    $form.BackColor       = $BgColor
    $form.Opacity         = $clampedOpacity

    # Size Presets Calculation
    switch ($Size) {
        "Medium" {
            $formWidth    = 380
            $formHeight   = 200
            $fontSize     = 10.5
            $dashSeparator = "----------------------------------------------------"
        }
        "Large" {
            $formWidth    = 460
            $formHeight   = 240
            $fontSize     = 12.0
            $dashSeparator = "------------------------------------------------------------------"
        }
        default { # Small
            $formWidth    = 310
            $formHeight   = 160
            $fontSize     = 9.0
            $dashSeparator = "-----------------------------------------------"
        }
    }

    $form.Size = New-Object System.Drawing.Size($formWidth, $formHeight)

    # Position Calculation
    $workingArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $padding = 20

    switch ($Position) {
        "TopRight" {
            $posX = $workingArea.Right - $form.Width - $padding
            $posY = $workingArea.Top + $padding
        }
        "BottomLeft" {
            $posX = $workingArea.Left + $padding
            $posY = $workingArea.Bottom - $form.Height - $padding
        }
        "TopLeft" {
            $posX = $workingArea.Left + $padding
            $posY = $workingArea.Top + $padding
        }
        default { # BottomRight
            $posX = $workingArea.Right - $form.Width - $padding
            $posY = $workingArea.Bottom - $form.Height - $padding
        }
    }

    $form.Location = New-Object System.Drawing.Point($posX, $posY)

    # Panel for Padding
    $panel = New-Object System.Windows.Forms.Panel
    $panel.Dock      = [System.Windows.Forms.DockStyle]::Fill
    $panel.Padding   = New-Object System.Windows.Forms.Padding(12)
    $panel.BackColor = $BgColor
    $form.Controls.Add($panel)

    # Top Accent Bar
    $accent = New-Object System.Windows.Forms.Panel
    $accent.Height    = 4
    $accent.Dock      = [System.Windows.Forms.DockStyle]::Top
    $accent.BackColor = $AccentColor
    $panel.Controls.Add($accent)

    # Build Text Lines
    $lines = @()
    $lines += $Title.ToUpper()
    $lines += $dashSeparator

    if ($FieldOrder -eq "EmailFirst") {
        if (-not [string]::IsNullOrWhiteSpace($SupportEmail)) { $lines += "Email:  $SupportEmail" }
        if (-not [string]::IsNullOrWhiteSpace($SupportPhone)) { $lines += "Phone:  $SupportPhone" }
    } else {
        if (-not [string]::IsNullOrWhiteSpace($SupportPhone)) { $lines += "Phone:  $SupportPhone" }
        if (-not [string]::IsNullOrWhiteSpace($SupportEmail)) { $lines += "Email:  $SupportEmail" }
    }
    if (-not [string]::IsNullOrWhiteSpace($SupportHours)) {
        $lines += "Hours:  $SupportHours"
    }
    $lines += ""

    $sysFields = @()
    if ($ShowHost) { $sysFields += "Host: $ComputerName" }
    if ($ShowUser) { $sysFields += "User: $UserName" }
    if ($sysFields.Count -gt 0) { $lines += ($sysFields -join "  |  ") }

    $detailFields = @()
    if ($ShowIP)     { $detailFields += "IP: $IPAddress" }
    if ($ShowSerial) { $detailFields += "Serial: $SerialNumber" }
    if ($detailFields.Count -gt 0) { $lines += ($detailFields -join "  |  ") }

    # Content Text Label
    $label = New-Object System.Windows.Forms.Label
    $label.Dock      = [System.Windows.Forms.DockStyle]::Fill
    $label.ForeColor = $TextColor
    $selectedFont    = try { New-Object System.Drawing.Font($FontFamily, $fontSize, [System.Drawing.FontStyle]::Regular) } catch { New-Object System.Drawing.Font("Segoe UI", $fontSize) }
    $label.Font      = $selectedFont
    $label.Padding   = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $label.Text      = ($lines -join "`n")
    $panel.Controls.Add($label)

    # --- Apply Desktop Background Z-Ordering & Extended Styles On Load ---
    $form.Add_Load({
        try {
            $GWL_EXSTYLE        = -20
            $WS_EX_TRANSPARENT  = 0x00000020
            $WS_EX_TOOLWINDOW   = 0x00000080
            $WS_EX_NOACTIVATE   = 0x08000000

            $hasWin32 = try { [bool]([System.Management.Automation.PSTypeName]'Win32OverlayHelper').Type } catch { $false }
            if ($hasWin32) {
                $currentStyle = [Win32OverlayHelper]::GetWindowLong($form.Handle, $GWL_EXSTYLE)
                $newStyle = ($currentStyle -bor $WS_EX_TRANSPARENT -bor $WS_EX_TOOLWINDOW -bor $WS_EX_NOACTIVATE)
                $null = [Win32OverlayHelper]::SetWindowLong($form.Handle, $GWL_EXSTYLE, $newStyle)

                if (-not $AlwaysOnTop) {
                    $Progman = [Win32OverlayHelper]::FindWindow("Progman", $null)
                    if ($Progman -ne [IntPtr]::Zero) {
                        $null = [Win32OverlayHelper]::SetParent($form.Handle, $Progman)
                    }

                    $HWND_BOTTOM      = [IntPtr]1
                    $SWP_NOSIZE       = 0x0001
                    $SWP_NOMOVE       = 0x0002
                    $SWP_NOACTIVATE   = 0x0010
                    $SWP_FRAMECHANGED = 0x0020
                    $flags = $SWP_NOSIZE -bor $SWP_NOMOVE -bor $SWP_NOACTIVATE -bor $SWP_FRAMECHANGED
                    $null = [Win32OverlayHelper]::SetWindowPos($form.Handle, $HWND_BOTTOM, 0, 0, 0, 0, $flags)
                }
            }

            Write-Log "Overlay window styles applied successfully." "INFO"
        } catch {
            Write-Log "Non-fatal error setting window Z-order in Form_Load: $_" "WARN"
        }
    })

    $form.Show()
    $form.Refresh()
    [System.Windows.Forms.Application]::Run($form)

} catch {
    Write-Log "Fatal error in overlay loop: $_" "ERROR"
    try {
        [System.Windows.Forms.MessageBox]::Show("Error starting desktop overlay:`n`n$_", "Overlay Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    } catch {}
    Start-Sleep -Seconds 5
    exit 1
}
'@

    return ($headerBlock + "`r`n" + $bodyBlock)
}

function Get-OverlayInstallScriptContent {
    [CmdletBinding()]
    param()

    return @'
<#
.SYNOPSIS
    Installer Script for IT Support Desktop Overlay
.DESCRIPTION
    Deploys overlay files to C:\ProgramData\ITSupportOverlay, registers a
    Scheduled Task for future user logons, AND immediately launches the overlay
    in the active interactive session (perfect for 'Run in Sandbox' right-click testing).
.NOTES
    Script Name   : Install-ITOverlay.ps1
    Author        : JP
    Version       : 1.1.0
    Log Path      : C:\Logs\DesktopOverlay\Install.log
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string]$LogPath = "C:\Logs\DesktopOverlay\Install.log"
)

# --- Logging Helper ---
function Write-InstallLog {
    param(
        [string]$Message,
        [ValidateSet("INFO", "WARN", "ERROR")][string]$Level = "INFO"
    )
    $TimeStamp = Get-Date -Format "dd/MM/yy HH:mm:ss"
    $FormattedMessage = "[$TimeStamp] [$Level] [PID:$PID] $Message"

    switch ($Level) {
        "ERROR" { Write-Host $FormattedMessage -ForegroundColor Red }
        "WARN"  { Write-Host $FormattedMessage -ForegroundColor Yellow }
        default { Write-Host $FormattedMessage -ForegroundColor Cyan }
    }

    try {
        $LogDir = Split-Path -Path $LogPath -Parent
        if (-not (Test-Path -Path $LogDir)) {
            $null = New-Item -Path $LogDir -ItemType Directory -Force -ErrorAction Stop
        }
        Add-Content -Path $LogPath -Value $FormattedMessage -ErrorAction Stop
    } catch {}
}

Write-InstallLog "--- Starting IT Support Desktop Overlay Installer ---" "INFO"

# --- In-Memory Guard ---
if ($PSScriptRoot -match "^iex" -or [string]::IsNullOrEmpty($PSScriptRoot)) {
    Write-InstallLog "In-memory execution (via iex / WebString) detected. Aborting." "ERROR"
    Write-Error "In-memory execution is not supported. Please extract the package locally before running."
    exit 1
}

$InstallDir = "C:\ProgramData\ITSupportOverlay"
$TaskName   = "ITSupportOverlay"

try {
    Write-InstallLog "Creating installation directory: $InstallDir" "INFO"
    if (-not (Test-Path -Path $InstallDir)) {
        $null = New-Item -Path $InstallDir -ItemType Directory -Force -ErrorAction Stop
        Write-InstallLog "Directory created successfully." "INFO"
    }

    # Copy script files
    $SourceScript = Join-Path -Path $PSScriptRoot -ChildPath "Start-ITOverlay.ps1"
    Write-InstallLog "Looking for source script at: $SourceScript" "INFO"
    if (Test-Path -Path $SourceScript) {
        Copy-Item -Path $SourceScript -Destination "$InstallDir\Start-ITOverlay.ps1" -Force -ErrorAction Stop
        Write-InstallLog "Overlay script copied to $InstallDir\Start-ITOverlay.ps1" "INFO"
    } else {
        Write-InstallLog "Source script Start-ITOverlay.ps1 not found in $PSScriptRoot" "ERROR"
        exit 1
    }

    # Register Scheduled Task (Runs on Logon of ANY user for persistent Intune deployments)
    Write-InstallLog "Registering Scheduled Task: $TaskName" "INFO"

    $Action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-WindowStyle Hidden -ExecutionPolicy Bypass -File `"$InstallDir\Start-ITOverlay.ps1`""
    $Trigger = New-ScheduledTaskTrigger -AtLogOn
    $Settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit 0 -Priority 7

    # Register task under Users group
    try {
        $null = Register-ScheduledTask -TaskName $TaskName -Action $Action -Trigger $Trigger -Settings $Settings -User "Builtin\Users" -Force -ErrorAction Stop
        Write-InstallLog "Scheduled Task '$TaskName' registered successfully." "INFO"
    } catch {
        Write-InstallLog "Scheduled task registration warning (running without task scheduler): $_" "WARN"
    }

    # --- IMMEDIATE LAUNCH FOR ACTIVE SESSION (Crucial for 'Run in Sandbox' right-click testing) ---
    Write-InstallLog "Launching Start-ITOverlay.ps1 directly for immediate desktop display..." "INFO"

    # Direct process launch guarantees the overlay shows immediately on Sandbox desktop
    Start-Process powershell.exe -ArgumentList "-WindowStyle Hidden -ExecutionPolicy Bypass -File `"$InstallDir\Start-ITOverlay.ps1`"" -WindowStyle Hidden
    Write-InstallLog "Overlay process spawned directly via Start-Process." "INFO"

    Write-InstallLog "Installation completed successfully." "INFO"
} catch {
    Write-InstallLog "Installation failed with error: $_" "ERROR"
    exit 1
}
'@
}

function Get-OverlayDetectScriptContent {
    [CmdletBinding()]
    param(
        [string]$TargetVersion = '1.0.0'
    )

    $versionLit = ConvertTo-SingleQuotedLiteral -Value $TargetVersion

    $header = @"
<#
.SYNOPSIS
    Detection Script for IT Support Desktop Overlay
.DESCRIPTION
    Verifies that C:\ProgramData\ITSupportOverlay\Start-ITOverlay.ps1 and the ITSupportOverlay
    Scheduled Task exist and match the target BuildVersion. Logs results to C:\Logs\DesktopOverlay\Detection.log.
.NOTES
    Script Name   : Detect-ITOverlay.ps1
    Author        : JP
    Version       : 1.1.0
    Log Path      : C:\Logs\DesktopOverlay\Detection.log
#>
param(
    [string]`$TargetVersion = $versionLit
)
"@

    $body = @'

$InstallDir = "C:\ProgramData\ITSupportOverlay"
$ScriptFile = "$InstallDir\Start-ITOverlay.ps1"
$TaskName   = "ITSupportOverlay"
$LogDir     = "C:\Logs\DesktopOverlay"
$LogFile    = "$LogDir\Detection.log"

function Write-DetectLog {
    param([string]$Message)
    try {
        if (-not (Test-Path -Path $LogDir)) {
            $null = New-Item -Path $LogDir -ItemType Directory -Force -ErrorAction Stop
        }
        $TimeStamp = Get-Date -Format "dd/MM/yy HH:mm:ss"
        Add-Content -Path $LogFile -Value "[$TimeStamp] [DETECTION] $Message" -ErrorAction Stop
    } catch {}
}

$FileExists = Test-Path -Path $ScriptFile
$TaskExists = try { Get-ScheduledTask -TaskName $TaskName -ErrorAction Stop } catch { $null }

if (-not $FileExists -or -not $TaskExists) {
    Write-DetectLog "Status: NOT INSTALLED (File or Task missing)"
    exit 1
}

# Version Check for Overwrite / Update Deployments
$installedContent = try { Get-Content -Path $ScriptFile -Raw -ErrorAction Stop } catch { $null }
if ($installedContent -match '\[string\]\$BuildVersion\s*=\s*["'']([^"'']*)["'']') {
    $InstalledVersion = $Matches[1]
    Write-DetectLog "Version Check -> Installed: $InstalledVersion | Target: $TargetVersion"
    if ($InstalledVersion -ne $TargetVersion) {
        Write-DetectLog "Status: OUTDATED VERSION ($InstalledVersion != $TargetVersion). Triggering Intune reinstall update."
        exit 1
    }
}

Write-DetectLog "Status: INSTALLED & COMPLIANT ($TargetVersion)"
Write-Output "ITSupportOverlay Installed ($TargetVersion)"
exit 0
'@

    return ($header + "`r`n" + $body)
}

function Get-OverlayUninstallScriptContent {
    [CmdletBinding()]
    param()

    return @'
<#
.SYNOPSIS
    Uninstaller Script for IT Support Desktop Overlay
.DESCRIPTION
    Stops running overlay processes, deletes the Scheduled Task,
    and removes installation files from C:\ProgramData\ITSupportOverlay.
.NOTES
    Script Name   : Uninstall-ITOverlay.ps1
    Author        : JP
    Version       : 1.1.0
    Log Path      : C:\Logs\DesktopOverlay\Uninstall.log
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string]$LogPath = "C:\Logs\DesktopOverlay\Uninstall.log"
)

$InstallDir = "C:\ProgramData\ITSupportOverlay"
$TaskName   = "ITSupportOverlay"

function Write-UninstallLog {
    param([string]$Message, [string]$Level = "INFO")
    $TimeStamp = Get-Date -Format "dd/MM/yy HH:mm:ss"
    $Entry = "[$TimeStamp] [$Level] $Message"
    Write-Host $Entry
    try {
        $LogDir = Split-Path -Path $LogPath -Parent
        if (-not (Test-Path -Path $LogDir)) {
            $null = New-Item -Path $LogDir -ItemType Directory -Force -ErrorAction Stop
        }
        Add-Content -Path $LogPath -Value $Entry -ErrorAction Stop
    } catch {}
}

Write-UninstallLog -Message "=== Uninstalling IT Support Desktop Overlay ===" -Level "INFO"

# Unregister Scheduled Task
$existingTask = try { Get-ScheduledTask -TaskName $TaskName -ErrorAction Stop } catch { $null }
if ($existingTask) {
    if ($PSCmdlet.ShouldProcess($TaskName, "Unregister Scheduled Task")) {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false | Out-Null
        Write-UninstallLog -Message "Unregistered Scheduled Task: $TaskName" -Level "SUCCESS"
    }
}

# Stop running processes running Start-ITOverlay.ps1
$overlayProcs = try { Get-CimInstance -ClassName Win32_Process -Filter "Name='powershell.exe'" -ErrorAction Stop } catch { @() }
$overlayProcs |
    Where-Object { $_.CommandLine -like "*Start-ITOverlay.ps1*" } |
    ForEach-Object {
        if ($PSCmdlet.ShouldProcess("PID $($_.ProcessId)", "Stop running Start-ITOverlay.ps1 process")) {
            try { Stop-Process -Id $_.ProcessId -Force -ErrorAction Stop } catch {}
        }
    }

# Delete Installation Directory
if (Test-Path -Path $InstallDir) {
    if ($PSCmdlet.ShouldProcess($InstallDir, "Remove installation directory")) {
        try { Remove-Item -Path $InstallDir -Recurse -Force -ErrorAction Stop } catch {}
        Write-UninstallLog -Message "Removed installation directory: $InstallDir" -Level "SUCCESS"
    }
}

Write-UninstallLog -Message "=== Uninstallation completed successfully ===" -Level "SUCCESS"
'@
}

# --- Self-Contained IntuneWinAppUtil Resolver & Package Builder ---
function Resolve-IntuneWinAppUtil {
    [CmdletBinding()]
    param()

    if (-not [string]::IsNullOrWhiteSpace($Script:RootPath)) {
        $localTool = Join-Path -Path $Script:RootPath -ChildPath 'IntuneWinAppUtil.exe'
        if (Test-Path -Path $localTool -PathType Leaf) {
            Write-StudioLog "Using local IntuneWinAppUtil.exe: $localTool" 'INFO'
            return $localTool
        }
    }

    $cacheDir  = Join-Path -Path $env:LOCALAPPDATA -ChildPath 'IntuneWinAppUtil'
    $cacheTool = Join-Path -Path $cacheDir -ChildPath 'IntuneWinAppUtil.exe'
    if (Test-Path -Path $cacheTool -PathType Leaf) {
        $cachedSig = try { Get-AuthenticodeSignature -FilePath $cacheTool -ErrorAction Stop } catch { $null }
        if ($cachedSig -and $cachedSig.Status -eq 'Valid') {
            Write-StudioLog "Using cached IntuneWinAppUtil.exe: $cacheTool" 'INFO'
            return $cacheTool
        }
        try { Remove-Item -Path $cacheTool -Force -ErrorAction Stop } catch {}
    }

    $cmdTool = Get-Command -Name 'IntuneWinAppUtil.exe' -ErrorAction SilentlyContinue
    if ($cmdTool -and $cmdTool.Source -and (Test-Path -Path $cmdTool.Source -PathType Leaf)) {
        Write-StudioLog "Using PATH IntuneWinAppUtil.exe: $($cmdTool.Source)" 'INFO'
        return $cmdTool.Source
    }

    if (-not (Test-Path -Path $cacheDir)) {
        $null = New-Item -Path $cacheDir -ItemType Directory -Force -ErrorAction Stop
    }

    $downloadUrl = 'https://github.com/microsoft/Microsoft-Win32-Content-Prep-Tool/raw/master/IntuneWinAppUtil.exe'
    Write-StudioLog "Downloading IntuneWinAppUtil.exe to $cacheTool" 'INFO'
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $prevProgress = $ProgressPreference
    $ProgressPreference = 'SilentlyContinue'
    try {
        Invoke-WebRequest -Uri $downloadUrl -OutFile $cacheTool -UseBasicParsing -ErrorAction Stop
    } finally {
        $ProgressPreference = $prevProgress
    }

    $sig = Get-AuthenticodeSignature -FilePath $cacheTool -ErrorAction Stop
    if ($sig.Status -ne 'Valid') {
        try { Remove-Item -Path $cacheTool -Force -ErrorAction Stop } catch {}
        throw "Authenticode signature check failed for IntuneWinAppUtil.exe ($($sig.Status))"
    }

    Write-StudioLog "Verified IntuneWinAppUtil.exe signature successfully." 'INFO'
    return $cacheTool
}

function Invoke-OverlayIntuneBuild {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary]$Config,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory
    )

    if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
        throw 'Output folder cannot be empty.'
    }

    $resolvedOutput = $OutputDirectory.Trim()
    if (-not (Test-Path -Path $resolvedOutput)) {
        $null = New-Item -Path $resolvedOutput -ItemType Directory -Force -ErrorAction Stop
    }

    $newBuildVersion = '1.0.' + (Get-Date -Format 'ddMMyy.HHmm')
    $stagingDir = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ('ITSupportOverlay_Stage_' + [Guid]::NewGuid().ToString('N'))

    $startScriptContent     = Get-OverlayStartScriptContent -Config $Config -BuildVersion $newBuildVersion
    $installScriptContent   = Get-OverlayInstallScriptContent
    $detectScriptContent    = Get-OverlayDetectScriptContent -TargetVersion $newBuildVersion
    $uninstallScriptContent = Get-OverlayUninstallScriptContent

    try {
        $null = New-Item -Path $stagingDir -ItemType Directory -Force -ErrorAction Stop

        Write-Utf8NoBomFile -Path (Join-Path -Path $stagingDir -ChildPath 'Start-ITOverlay.ps1')     -Content $startScriptContent
        Write-Utf8NoBomFile -Path (Join-Path -Path $stagingDir -ChildPath 'Install-ITOverlay.ps1')   -Content $installScriptContent
        Write-Utf8NoBomFile -Path (Join-Path -Path $stagingDir -ChildPath 'Detect-ITOverlay.ps1')    -Content $detectScriptContent
        Write-Utf8NoBomFile -Path (Join-Path -Path $stagingDir -ChildPath 'Uninstall-ITOverlay.ps1') -Content $uninstallScriptContent

        # When executed from a local clone of the repo, also keep src/ defaults synchronized
        if ($Script:IsLocalRepo) {
            $localStart  = Join-Path -Path $Script:RootPath -ChildPath 'src\Start-ITOverlay.ps1'
            $localDetect = Join-Path -Path $Script:RootPath -ChildPath 'src\Detect-ITOverlay.ps1'
            Write-Utf8NoBomFile -Path $localStart  -Content $startScriptContent
            Write-Utf8NoBomFile -Path $localDetect -Content $detectScriptContent
        }

        $toolPath = Resolve-IntuneWinAppUtil

        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName               = $toolPath
        $psi.Arguments              = "-c `"$stagingDir`" -s `"Install-ITOverlay.ps1`" -o `"$resolvedOutput`" -q"
        $psi.UseShellExecute        = $false
        $psi.CreateNoWindow         = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError  = $true

        $proc = [System.Diagnostics.Process]::Start($psi)
        $stdOut = $proc.StandardOutput.ReadToEnd()
        $stdErr = $proc.StandardError.ReadToEnd()
        $proc.WaitForExit()

        if ($proc.ExitCode -ne 0) {
            Write-StudioLog "IntuneWinAppUtil failed (exit $($proc.ExitCode)): $stdOut $stdErr" 'ERROR'
            throw "IntuneWinAppUtil.exe failed with exit code $($proc.ExitCode):`n$stdOut`n$stdErr"
        }

        $packageFile = Get-ChildItem -Path $resolvedOutput -Filter '*.intunewin' -File -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $packageFile) {
            throw "IntuneWinAppUtil.exe reported success, but no .intunewin file was found in '$resolvedOutput'."
        }

        $detectOutPath = Join-Path -Path $resolvedOutput -ChildPath 'Detect-ITOverlay.ps1'
        Write-Utf8NoBomFile -Path $detectOutPath -Content $detectScriptContent

        $generatedTimestamp = Get-Date -Format 'dd/MM/yy HH:mm:ss'
        $createdDateStr     = Get-Date -Format 'dd/MM/yy'
        $overlayTitle       = [string]$Config['Title']
        $overlayPhone       = [string]$Config['Phone']
        $overlayEmail       = [string]$Config['Email']
        $packageFileName    = $packageFile.Name

        $instructionsPath = Join-Path -Path $resolvedOutput -ChildPath 'Intune-Deployment-Instructions.txt'
        $instructionsContent = @"
========================================================================
MICROSOFT INTUNE WIN32 APP DEPLOYMENT GUIDE
Generated : $generatedTimestamp
========================================================================

STEP 1: SELECT APP PACKAGE FILE
------------------------------------------------------------------------
App package file:
$packageFileName


STEP 2: APP INFORMATION
------------------------------------------------------------------------
Name:
IT Support Desktop Overlay ($newBuildVersion)

Description (Copy & Paste everything between the === lines into Intune):
======================================================================
Deploys the non-interactive IT Support Desktop Overlay displaying
helpdesk contact details and live endpoint diagnostics on the desktop.
All runtime logs are saved to C:\Logs\DesktopOverlay\

PACKAGE DETAILS:
- Overlay Title : $overlayTitle
- Support Phone : $overlayPhone
- Support Email : $overlayEmail
- Author        : JP
- App Version   : $newBuildVersion
- Created       : $createdDateStr

WORKSTATION LOG LOCATION:
C:\Logs\DesktopOverlay\

LOG FILES IN THIS FOLDER:
- Install Log   : C:\Logs\DesktopOverlay\Install.log
- Overlay Log   : C:\Logs\DesktopOverlay\Overlay.log
- Detection Log : C:\Logs\DesktopOverlay\Detection.log
- Uninstall Log : C:\Logs\DesktopOverlay\Uninstall.log
======================================================================

Publisher:
Pheneox

App Version:
$newBuildVersion


STEP 3: PROGRAM
------------------------------------------------------------------------
Install command:
powershell.exe -ExecutionPolicy Bypass -WindowStyle Hidden -File .\Install-ITOverlay.ps1

Uninstall command:
powershell.exe -ExecutionPolicy Bypass -WindowStyle Hidden -File .\Uninstall-ITOverlay.ps1

Install behavior:
System

Device restart behavior:
No specific action


STEP 4: REQUIREMENTS
------------------------------------------------------------------------
Operating system architecture:
64-bit

Minimum operating system:
Windows 10 1909


STEP 5: DETECTION RULES
------------------------------------------------------------------------
Rules format:
Use a custom detection script

Script file:
Detect-ITOverlay.ps1

Run script as 32-bit process on 64-bit clients:
No

Enforce script signature check and run script silently:
No


========================================================================
FILES IN THIS OUTPUT FOLDER
========================================================================
- $packageFileName               : Upload to Intune Win32 App Package
- Detect-ITOverlay.ps1               : Upload to Intune Custom Detection Script
- Intune-Deployment-Instructions.txt : This deployment reference guide
========================================================================
"@
        Write-Utf8NoBomFile -Path $instructionsPath -Content $instructionsContent

        Write-StudioLog "Built package '$($packageFile.FullName)' (v$newBuildVersion)" 'INFO'

        return [PSCustomObject]@{
            PackagePath      = $packageFile.FullName
            DetectPath       = $detectOutPath
            InstructionsPath = $instructionsPath
            BuildVersion     = $newBuildVersion
            OutputDirectory  = $resolvedOutput
        }
    } finally {
        if (Test-Path -Path $stagingDir) {
            try { Remove-Item -Path $stagingDir -Recurse -Force -ErrorAction Stop } catch {}
        }
    }
}

if ($NoGui) {
    Add-Type -AssemblyName System.Drawing
    return
}

# --- Load WinForms & Drawing Assemblies ---
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# High-DPI Awareness
if (-not ([System.Management.Automation.PSTypeName]'StudioDpiHelper').Type) {
    $DpiSignature = @"
using System;
using System.Runtime.InteropServices;
public class StudioDpiHelper {
    [DllImport("user32.dll")]
    public static extern bool SetProcessDPIAware();
}
"@
    try { Add-Type -TypeDefinition $DpiSignature -ErrorAction Stop } catch {}
}
try { [StudioDpiHelper]::SetProcessDPIAware() | Out-Null } catch {}

# Painted Windows 11 Chrome Helper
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

$Script:IsDarkTheme = Get-SystemIsDarkTheme
if ($Script:IsDarkTheme) {
    $clrCanvas    = [System.Drawing.Color]::FromArgb(9, 17, 34)     # #091122
    $clrSurface   = [System.Drawing.Color]::FromArgb(13, 25, 46)    # #0D192E
    $clrInput     = [System.Drawing.Color]::FromArgb(11, 21, 40)    # #0B1528
    $clrLog       = [System.Drawing.Color]::FromArgb(5, 10, 20)     # #050A14
    $clrChrome    = [System.Drawing.Color]::FromArgb(7, 13, 25)     # #070D19
    $clrBorder    = [System.Drawing.Color]::FromArgb(38, 53, 77)    # #26354D
    $clrTeal      = [System.Drawing.Color]::FromArgb(45, 212, 191)  # #2DD4BF
    $clrTealText  = [System.Drawing.Color]::FromArgb(4, 47, 46)     # #042F2E
    $clrSecBtn    = [System.Drawing.Color]::FromArgb(19, 34, 58)    # #13223A
    $clrSecBtnFg  = [System.Drawing.Color]::FromArgb(226, 232, 240) # #E2E8F0
    $clrTextPrim  = [System.Drawing.Color]::FromArgb(248, 250, 252) # #F8FAFC
    $clrTextSec   = [System.Drawing.Color]::FromArgb(203, 213, 225) # #CBD5E1
    $clrTextMuted = [System.Drawing.Color]::FromArgb(148, 163, 184) # #94A3B8
    $clrOk        = [System.Drawing.Color]::FromArgb(52, 211, 153)  # #34D399
    $clrErr       = [System.Drawing.Color]::FromArgb(248, 113, 113) # #F87171
    $clrDangerBg  = [System.Drawing.Color]::FromArgb(46, 23, 36)
    $clrDangerBr  = [System.Drawing.Color]::FromArgb(153, 27, 27)
    $clrDangerFg  = [System.Drawing.Color]::FromArgb(252, 165, 165) # #FCA5A5
} else {
    $clrCanvas    = [System.Drawing.Color]::FromArgb(248, 249, 255) # #F8F9FF
    $clrSurface   = [System.Drawing.Color]::FromArgb(255, 255, 255) # #FFFFFF
    $clrInput     = [System.Drawing.Color]::FromArgb(248, 250, 252) # #F8FAFC
    $clrLog       = [System.Drawing.Color]::FromArgb(241, 245, 249) # #F1F5F9
    $clrChrome    = [System.Drawing.Color]::FromArgb(255, 255, 255) # #FFFFFF
    $clrBorder    = [System.Drawing.Color]::FromArgb(203, 213, 225) # #CBD5E1
    $clrTeal      = [System.Drawing.Color]::FromArgb(37, 99, 235)   # #2563EB
    $clrTealText  = [System.Drawing.Color]::FromArgb(255, 255, 255) # #FFFFFF
    $clrSecBtn    = [System.Drawing.Color]::FromArgb(248, 250, 252) # #F8FAFC
    $clrSecBtnFg  = [System.Drawing.Color]::FromArgb(51, 65, 85)    # #334155
    $clrTextPrim  = [System.Drawing.Color]::FromArgb(15, 23, 42)    # #0F172A
    $clrTextSec   = [System.Drawing.Color]::FromArgb(51, 65, 85)    # #334155
    $clrTextMuted = [System.Drawing.Color]::FromArgb(100, 116, 139) # #64748B
    $clrOk        = [System.Drawing.Color]::FromArgb(5, 150, 105)   # #059669
    $clrErr       = [System.Drawing.Color]::FromArgb(220, 38, 38)   # #DC2626
    $clrDangerBg  = [System.Drawing.Color]::FromArgb(254, 226, 226) # #FEE2E2
    $clrDangerBr  = [System.Drawing.Color]::FromArgb(239, 68, 68)   # #EF4444
    $clrDangerFg  = [System.Drawing.Color]::FromArgb(185, 28, 28)   # #B91C1C
}

# --- Config State ---
$Config = [ordered]@{
    Title        = "IT SUPPORT HELPDESK"
    Phone        = "0800 123 4567"
    Email        = "support@company.com"
    Hours        = "Mon-Fri: 08:30 - 17:00"
    FieldOrder   = "PhoneFirst"
    Position     = "BottomRight"
    Size         = "Small"
    FontFamily   = "Segoe UI"
    AlwaysOnTop  = $false
    Opacity      = 0.92
    AccentColor  = [System.Drawing.Color]::FromArgb(14, 165, 233)
    BgColor      = [System.Drawing.Color]::FromArgb(26, 32, 44)
    TextColor    = [System.Drawing.Color]::FromArgb(241, 245, 249)
    ShowHost     = $true
    ShowUser     = $true
    ShowIP       = $true
    ShowSerial   = $true
}

# --- Obsidian Dark + Bundled Figtree WinForms Helpers ---
$Script:UiFontCollection = New-Object System.Drawing.Text.PrivateFontCollection
$Script:UiFigtreeFamily = $null

function New-UiFont {
    [CmdletBinding()]
    param(
        [float]$Size = 9.5,
        [System.Drawing.FontStyle]$Style = [System.Drawing.FontStyle]::Regular,
        [switch]$Monospace
    )
    if ($Monospace) {
        foreach ($monoName in @('Cascadia Mono', 'Consolas', 'Courier New')) {
            try {
                return New-Object System.Drawing.Font($monoName, $Size, $Style)
            } catch {}
        }
    }
    if ($null -ne $Script:UiFigtreeFamily) {
        try {
            if ($Script:UiFigtreeFamily.IsStyleAvailable($Style)) {
                return New-Object System.Drawing.Font($Script:UiFigtreeFamily, $Size, $Style)
            } elseif ($Script:UiFigtreeFamily.IsStyleAvailable([System.Drawing.FontStyle]::Regular)) {
                return New-Object System.Drawing.Font($Script:UiFigtreeFamily, $Size, [System.Drawing.FontStyle]::Regular)
            }
        } catch {}
    }
    return New-Object System.Drawing.Font('Segoe UI', $Size, $Style)
}

function Initialize-StandardWinForm {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.Form]$Form
    )

    $fontFiles = @('Figtree-Regular.ttf', 'Figtree-SemiBold.ttf', 'Figtree-Bold.ttf')
    $resolvedFontDir = $null

    if ($Script:RootPath) {
        $probe = $Script:RootPath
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
                $null = New-Item -Path $cacheDir -ItemType Directory -Force -ErrorAction Stop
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
        foreach ($ff in $fontFiles) {
            $fullFontPath = Join-Path -Path $resolvedFontDir -ChildPath $ff
            if (Test-Path -Path $fullFontPath -PathType Leaf) {
                try {
                    $Script:UiFontCollection.AddFontFile($fullFontPath)
                } catch {}
            }
        }
        if ($Script:UiFontCollection.Families.Count -gt 0) {
            $Script:UiFigtreeFamily = $Script:UiFontCollection.Families | Where-Object { $_.Name -eq 'Figtree' } | Select-Object -First 1
            if ($null -eq $Script:UiFigtreeFamily) {
                $Script:UiFigtreeFamily = $Script:UiFontCollection.Families[0]
            }
        }
    }

    $workArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $targetWidth  = [int][Math]::Round([Math]::Min($workArea.Width - 24,  [Math]::Max(860, [Math]::Min(1440, $workArea.Width * 0.70))))
    $targetHeight = [int][Math]::Round([Math]::Min($workArea.Height - 24, [Math]::Max(640, [Math]::Min(900,  $workArea.Height * 0.80))))

    $Form.StartPosition   = [System.Windows.Forms.FormStartPosition]::Manual
    $Form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::Sizable
    $Form.MaximizeBox     = $true
    $Form.Size            = New-Object System.Drawing.Size($targetWidth, $targetHeight)
    $Form.MinimumSize     = New-Object System.Drawing.Size([Math]::Min(860, $targetWidth), [Math]::Min(640, $targetHeight))
    $left = [int][Math]::Round($workArea.Left + (($workArea.Width - $targetWidth) / 2))
    $top  = [int][Math]::Round($workArea.Top + (($workArea.Height - $targetHeight) / 2))
    $Form.Location        = New-Object System.Drawing.Point($left, $top)
    $Form.BackColor       = $clrCanvas
    $Form.ForeColor       = $clrTextPrim
    $Form.Font            = New-UiFont -Size 9.5
}

function New-BorderedPanel {
    param([int]$PaddingAll = 14)
    $outer = New-Object System.Windows.Forms.Panel
    $outer.BackColor = $clrBorder
    $outer.Padding = New-Object System.Windows.Forms.Padding(1)
    $inner = New-Object System.Windows.Forms.Panel
    $inner.Dock = [System.Windows.Forms.DockStyle]::Fill
    $inner.BackColor = $clrSurface
    $inner.Padding = New-Object System.Windows.Forms.Padding($PaddingAll)
    $outer.Controls.Add($inner)
    return @{ Outer = $outer; Inner = $inner }
}

function Set-InputStyle {
    param($Ctrl)
    $Ctrl.BackColor = $clrInput
    $Ctrl.ForeColor = $clrTextPrim
    if ($Ctrl -is [System.Windows.Forms.TextBox]) {
        $Ctrl.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    } elseif ($Ctrl -is [System.Windows.Forms.ComboBox]) {
        $Ctrl.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    }
}

# --- Form Setup ---
$studio = New-Object System.Windows.Forms.Form
$studio.Text = "IT Support Overlay Studio v1.2.0"
Initialize-StandardWinForm -Form $studio
$studio.Add_HandleCreated({
    try {
        if ('Win11ChromeHelper' -as [type]) {
            [Win11ChromeHelper]::ApplyWindowChrome($studio.Handle, $Script:IsDarkTheme)
        }
    } catch {}
})

# --- Header ---
$headerPanel = New-Object System.Windows.Forms.Panel
$headerPanel.Dock      = [System.Windows.Forms.DockStyle]::Top
$headerPanel.Height    = 64
$headerPanel.BackColor = $clrChrome
$headerPanel.Padding   = New-Object System.Windows.Forms.Padding(20, 10, 20, 10)
$studio.Controls.Add($headerPanel)

$headerBorder = New-Object System.Windows.Forms.Panel
$headerBorder.Dock = [System.Windows.Forms.DockStyle]::Bottom
$headerBorder.Height = 1
$headerBorder.BackColor = $clrBorder
$headerPanel.Controls.Add($headerBorder)

$headerTitle = New-Object System.Windows.Forms.Label
$headerTitle.Text      = "IT Support Overlay Studio"
$headerTitle.Font      = New-UiFont -Size 14.5 -Style ([System.Drawing.FontStyle]::Bold)
$headerTitle.ForeColor = $clrTextPrim
$headerTitle.Location  = New-Object System.Drawing.Point(20, 10)
$headerTitle.AutoSize  = $true
$headerPanel.Controls.Add($headerTitle)

$headerSub = New-Object System.Windows.Forms.Label
$headerSub.Text      = "Customize design, preview live, and export Intune (.intunewin) package"
$headerSub.Font      = New-UiFont -Size 9
$headerSub.ForeColor = $clrTextMuted
$headerSub.Location  = New-Object System.Drawing.Point(20, 35)
$headerSub.AutoSize  = $true
$headerPanel.Controls.Add($headerSub)

# --- Single-Row Footer ---
$footerPanel = New-Object System.Windows.Forms.Panel
$footerPanel.Dock = [System.Windows.Forms.DockStyle]::Bottom
$footerPanel.Height = 58
$footerPanel.BackColor = $clrChrome
$studio.Controls.Add($footerPanel)

$footerBorder = New-Object System.Windows.Forms.Panel
$footerBorder.Dock = [System.Windows.Forms.DockStyle]::Top
$footerBorder.Height = 1
$footerBorder.BackColor = $clrBorder
$footerPanel.Controls.Add($footerBorder)

$footerTable = New-Object System.Windows.Forms.TableLayoutPanel
$footerTable.Dock = [System.Windows.Forms.DockStyle]::Fill
$footerTable.Padding = New-Object System.Windows.Forms.Padding(20, 10, 20, 10)
$footerTable.ColumnCount = 2
$footerTable.RowCount = 1
[void]$footerTable.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$footerTable.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
$footerPanel.Controls.Add($footerTable)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Dock      = [System.Windows.Forms.DockStyle]::Fill
$lblStatus.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
$lblStatus.AutoEllipsis = $true
$lblStatus.ForeColor = $clrTextMuted
$lblStatus.Font      = New-UiFont -Size 9
$lblStatus.Text      = "Ready. Adjust overlay properties and export to Intune."
$footerTable.Controls.Add($lblStatus, 0, 0)

$footerActions = New-Object System.Windows.Forms.FlowLayoutPanel
$footerActions.AutoSize = $true
$footerActions.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
$footerActions.WrapContents = $false
$footerActions.Margin = New-Object System.Windows.Forms.Padding(12, 0, 0, 0)
$footerTable.Controls.Add($footerActions, 1, 0)

$btnOpenOutput = New-Object System.Windows.Forms.Button
$btnOpenOutput.Text      = "Open Output Folder"
$btnOpenOutput.Size      = New-Object System.Drawing.Size(150, 34)
$btnOpenOutput.Margin    = New-Object System.Windows.Forms.Padding(0, 0, 10, 0)
$btnOpenOutput.BackColor = $clrSecBtn
$btnOpenOutput.ForeColor = $clrSecBtnFg
$btnOpenOutput.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$btnOpenOutput.FlatAppearance.BorderSize = 1
$btnOpenOutput.FlatAppearance.BorderColor = $clrBorder
$btnOpenOutput.Font      = New-UiFont -Size 9 -Style ([System.Drawing.FontStyle]::Bold)
$btnOpenOutput.Cursor    = [System.Windows.Forms.Cursors]::Hand
$footerActions.Controls.Add($btnOpenOutput)

$btnExport = New-Object System.Windows.Forms.Button
$btnExport.Text      = "Export and Build Intune Package"
$btnExport.Size      = New-Object System.Drawing.Size(245, 34)
$btnExport.Margin    = New-Object System.Windows.Forms.Padding(0)
$btnExport.BackColor = $clrTeal
$btnExport.ForeColor = $clrTealText
$btnExport.Font      = New-UiFont -Size 9.5 -Style ([System.Drawing.FontStyle]::Bold)
$btnExport.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$btnExport.FlatAppearance.BorderSize = 0
$btnExport.Cursor    = [System.Windows.Forms.Cursors]::Hand
$footerActions.Controls.Add($btnExport)

# --- Main 2-Column Split ---
$mainSplit = New-Object System.Windows.Forms.TableLayoutPanel
$mainSplit.Dock = [System.Windows.Forms.DockStyle]::Fill
$mainSplit.BackColor = $clrCanvas
$mainSplit.Padding = New-Object System.Windows.Forms.Padding(18, 14, 18, 14)
$mainSplit.ColumnCount = 2
$mainSplit.RowCount = 1
[void]$mainSplit.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 52)))
[void]$mainSplit.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 48)))
[void]$mainSplit.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$studio.Controls.Add($mainSplit)
$mainSplit.BringToFront()

$leftWrap = New-BorderedPanel -PaddingAll 14
$leftWrap.Outer.Dock = [System.Windows.Forms.DockStyle]::Fill
$leftWrap.Outer.Margin = New-Object System.Windows.Forms.Padding(0, 0, 10, 0)
$mainSplit.Controls.Add($leftWrap.Outer, 0, 0)
$leftPanel = $leftWrap.Inner
$leftPanel.AutoScroll = $true

$rightWrap = New-BorderedPanel -PaddingAll 14
$rightWrap.Outer.Dock = [System.Windows.Forms.DockStyle]::Fill
$rightWrap.Outer.Margin = New-Object System.Windows.Forms.Padding(10, 0, 0, 0)
$mainSplit.Controls.Add($rightWrap.Outer, 1, 0)
$rightPanel = $rightWrap.Inner

function Add-SectionLabel ($parent, $text, $yPos) {
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text      = $text
    $lbl.Font      = New-UiFont -Size 9.5 -Style ([System.Drawing.FontStyle]::Bold)
    $lbl.ForeColor = $clrTeal
    $lbl.Location  = New-Object System.Drawing.Point(12, $yPos)
    $lbl.AutoSize  = $true
    $parent.Controls.Add($lbl)
}

# --- LEFT PANEL: CONTROLS ---

# Section 1: Content and Typography
Add-SectionLabel $leftPanel "1. CONTENT & TYPOGRAPHY" 10

# Title Text
$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = "Header Title:"; $lblTitle.ForeColor = $clrTextSec; $lblTitle.Location = New-Object System.Drawing.Point(12, 38); $lblTitle.AutoSize = $true; $leftPanel.Controls.Add($lblTitle)
$txtTitle = New-Object System.Windows.Forms.TextBox
$txtTitle.Text = $Config.Title; $txtTitle.Location = New-Object System.Drawing.Point(130, 35); $txtTitle.Size = New-Object System.Drawing.Size(295, 24)
$txtTitle.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
Set-InputStyle $txtTitle; $leftPanel.Controls.Add($txtTitle)

# Phone
$lblPhone = New-Object System.Windows.Forms.Label
$lblPhone.Text = "Support Phone:"; $lblPhone.ForeColor = $clrTextSec; $lblPhone.Location = New-Object System.Drawing.Point(12, 68); $lblPhone.AutoSize = $true; $leftPanel.Controls.Add($lblPhone)
$txtPhone = New-Object System.Windows.Forms.TextBox
$txtPhone.Text = $Config.Phone; $txtPhone.Location = New-Object System.Drawing.Point(130, 65); $txtPhone.Size = New-Object System.Drawing.Size(295, 24)
$txtPhone.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
Set-InputStyle $txtPhone; $leftPanel.Controls.Add($txtPhone)

# Email
$lblEmail = New-Object System.Windows.Forms.Label
$lblEmail.Text = "Support Email:"; $lblEmail.ForeColor = $clrTextSec; $lblEmail.Location = New-Object System.Drawing.Point(12, 98); $lblEmail.AutoSize = $true; $leftPanel.Controls.Add($lblEmail)
$txtEmail = New-Object System.Windows.Forms.TextBox
$txtEmail.Text = $Config.Email; $txtEmail.Location = New-Object System.Drawing.Point(130, 95); $txtEmail.Size = New-Object System.Drawing.Size(295, 24)
$txtEmail.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
Set-InputStyle $txtEmail; $leftPanel.Controls.Add($txtEmail)

# Hours (Optional)
$lblHours = New-Object System.Windows.Forms.Label
$lblHours.Text = "Support Hours:"; $lblHours.ForeColor = $clrTextSec; $lblHours.Location = New-Object System.Drawing.Point(12, 128); $lblHours.AutoSize = $true; $leftPanel.Controls.Add($lblHours)
$txtHours = New-Object System.Windows.Forms.TextBox
$txtHours.Text = $Config.Hours; $txtHours.Location = New-Object System.Drawing.Point(130, 125); $txtHours.Size = New-Object System.Drawing.Size(295, 24)
$txtHours.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
Set-InputStyle $txtHours; $leftPanel.Controls.Add($txtHours)

# Font Family Combo
$lblFont = New-Object System.Windows.Forms.Label
$lblFont.Text = "Font Family:"; $lblFont.ForeColor = $clrTextSec; $lblFont.Location = New-Object System.Drawing.Point(12, 158); $lblFont.AutoSize = $true; $leftPanel.Controls.Add($lblFont)
$comboFont = New-Object System.Windows.Forms.ComboBox
$comboFont.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$null = $comboFont.Items.AddRange(@("Segoe UI", "Consolas", "Tahoma"))
$comboFont.SelectedItem = "Segoe UI"
$comboFont.Location = New-Object System.Drawing.Point(130, 155); $comboFont.Size = New-Object System.Drawing.Size(295, 24)
$comboFont.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
Set-InputStyle $comboFont; $leftPanel.Controls.Add($comboFont)

# Field Order Combo
$lblOrder = New-Object System.Windows.Forms.Label
$lblOrder.Text = "Field Order:"; $lblOrder.ForeColor = $clrTextSec; $lblOrder.Location = New-Object System.Drawing.Point(12, 188); $lblOrder.AutoSize = $true; $leftPanel.Controls.Add($lblOrder)
$comboOrder = New-Object System.Windows.Forms.ComboBox
$comboOrder.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$null = $comboOrder.Items.AddRange(@("Phone First (Phone then Email)", "Email First (Email then Phone)"))
$comboOrder.SelectedIndex = 0
$comboOrder.Location = New-Object System.Drawing.Point(130, 185); $comboOrder.Size = New-Object System.Drawing.Size(295, 24)
$comboOrder.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
Set-InputStyle $comboOrder; $leftPanel.Controls.Add($comboOrder)

# Section 2: Colors & Theme
Add-SectionLabel $leftPanel "2. THEME COLORS & OPACITY" 222

# Accent Color Picker Button
$btnAccent = New-Object System.Windows.Forms.Button
$btnAccent.Text      = "Accent Color"
$btnAccent.Location  = New-Object System.Drawing.Point(12, 248)
$btnAccent.Size      = New-Object System.Drawing.Size(125, 28)
$btnAccent.BackColor = $Config.AccentColor
$btnAccent.ForeColor = [System.Drawing.Color]::White
$btnAccent.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$btnAccent.FlatAppearance.BorderSize = 1
$btnAccent.FlatAppearance.BorderColor = $clrBorder
$leftPanel.Controls.Add($btnAccent)

# Background Color Picker Button
$btnBg = New-Object System.Windows.Forms.Button
$btnBg.Text      = "Background"
$btnBg.Location  = New-Object System.Drawing.Point(147, 248)
$btnBg.Size      = New-Object System.Drawing.Size(125, 28)
$btnBg.BackColor = $Config.BgColor
$btnBg.ForeColor = [System.Drawing.Color]::White
$btnBg.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$btnBg.FlatAppearance.BorderSize = 1
$btnBg.FlatAppearance.BorderColor = $clrBorder
$leftPanel.Controls.Add($btnBg)

# Text Color Picker Button
$btnText = New-Object System.Windows.Forms.Button
$btnText.Text      = "Text Color"
$btnText.Location  = New-Object System.Drawing.Point(282, 248)
$btnText.Size      = New-Object System.Drawing.Size(125, 28)
$btnText.BackColor = $Config.TextColor
$btnText.ForeColor = [System.Drawing.Color]::Black
$btnText.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$btnText.FlatAppearance.BorderSize = 1
$btnText.FlatAppearance.BorderColor = $clrBorder
$leftPanel.Controls.Add($btnText)

# Opacity Slider
$lblOpacity = New-Object System.Windows.Forms.Label
$lblOpacity.Text = "Card Opacity (92%):"; $lblOpacity.ForeColor = $clrTextSec; $lblOpacity.Location = New-Object System.Drawing.Point(12, 290); $lblOpacity.AutoSize = $true; $leftPanel.Controls.Add($lblOpacity)
$trackOpacity = New-Object System.Windows.Forms.TrackBar
$trackOpacity.Minimum = 60; $trackOpacity.Maximum = 100; $trackOpacity.Value = 92
$trackOpacity.BackColor = $clrSurface
$trackOpacity.Location = New-Object System.Drawing.Point(150, 284); $trackOpacity.Size = New-Object System.Drawing.Size(275, 40)
$trackOpacity.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$leftPanel.Controls.Add($trackOpacity)

# Section 3: Placement, Sizing & Z-Order Layer
Add-SectionLabel $leftPanel "3. PLACEMENT, SIZING & Z-ORDER" 334

# Position Combo
$lblPos = New-Object System.Windows.Forms.Label
$lblPos.Text = "Screen Corner:"; $lblPos.ForeColor = $clrTextSec; $lblPos.Location = New-Object System.Drawing.Point(12, 362); $lblPos.AutoSize = $true; $leftPanel.Controls.Add($lblPos)
$comboPos = New-Object System.Windows.Forms.ComboBox
$comboPos.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$null = $comboPos.Items.AddRange(@("BottomRight", "TopRight", "BottomLeft", "TopLeft"))
$comboPos.SelectedItem = "BottomRight"
$comboPos.Location = New-Object System.Drawing.Point(130, 359); $comboPos.Size = New-Object System.Drawing.Size(295, 24)
$comboPos.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
Set-InputStyle $comboPos; $leftPanel.Controls.Add($comboPos)

# Widget Size Combo
$lblSize = New-Object System.Windows.Forms.Label
$lblSize.Text = "Widget Size:"; $lblSize.ForeColor = $clrTextSec; $lblSize.Location = New-Object System.Drawing.Point(12, 394); $lblSize.AutoSize = $true; $leftPanel.Controls.Add($lblSize)
$comboSize = New-Object System.Windows.Forms.ComboBox
$comboSize.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$null = $comboSize.Items.AddRange(@("Small (310 x 160 px)", "Medium (380 x 200 px)", "Large (460 x 240 px)"))
$comboSize.SelectedIndex = 0
$comboSize.Location = New-Object System.Drawing.Point(130, 391); $comboSize.Size = New-Object System.Drawing.Size(295, 24)
$comboSize.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
Set-InputStyle $comboSize; $leftPanel.Controls.Add($comboSize)

# Z-Order Layer Combo
$lblLayer = New-Object System.Windows.Forms.Label
$lblLayer.Text = "Z-Order Layer:"; $lblLayer.ForeColor = $clrTextSec; $lblLayer.Location = New-Object System.Drawing.Point(12, 426); $lblLayer.AutoSize = $true; $leftPanel.Controls.Add($lblLayer)
$comboLayer = New-Object System.Windows.Forms.ComboBox
$comboLayer.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$null = $comboLayer.Items.AddRange(@("Desktop Background (Behind Apps)", "Always On Top"))
$comboLayer.SelectedIndex = 0
$comboLayer.Location = New-Object System.Drawing.Point(130, 423); $comboLayer.Size = New-Object System.Drawing.Size(295, 24)
$comboLayer.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
Set-InputStyle $comboLayer; $leftPanel.Controls.Add($comboLayer)

# Section 4: System Fields Toggle
Add-SectionLabel $leftPanel "4. VISIBLE DIAGNOSTIC FIELDS" 464

$chkHost = New-Object System.Windows.Forms.CheckBox
$chkHost.Text = "Host Name"; $chkHost.Checked = $true; $chkHost.ForeColor = $clrTextSec; $chkHost.Location = New-Object System.Drawing.Point(14, 492); $chkHost.AutoSize = $true; $leftPanel.Controls.Add($chkHost)

$chkUser = New-Object System.Windows.Forms.CheckBox
$chkUser.Text = "User Name"; $chkUser.Checked = $true; $chkUser.ForeColor = $clrTextSec; $chkUser.Location = New-Object System.Drawing.Point(116, 492); $chkUser.AutoSize = $true; $leftPanel.Controls.Add($chkUser)

$chkIP = New-Object System.Windows.Forms.CheckBox
$chkIP.Text = "IPv4 Address"; $chkIP.Checked = $true; $chkIP.ForeColor = $clrTextSec; $chkIP.Location = New-Object System.Drawing.Point(218, 492); $chkIP.AutoSize = $true; $leftPanel.Controls.Add($chkIP)

$chkSerial = New-Object System.Windows.Forms.CheckBox
$chkSerial.Text = "Serial Number"; $chkSerial.Checked = $true; $chkSerial.ForeColor = $clrTextSec; $chkSerial.Location = New-Object System.Drawing.Point(324, 492); $chkSerial.AutoSize = $true; $leftPanel.Controls.Add($chkSerial)

# Section 5: Output Folder
Add-SectionLabel $leftPanel "5. OUTPUT FOLDER" 530

$txtOutputDir = New-Object System.Windows.Forms.TextBox
$txtOutputDir.Text = $Script:DefaultOutputDir
$txtOutputDir.Location = New-Object System.Drawing.Point(12, 558)
$txtOutputDir.Size = New-Object System.Drawing.Size(320, 24)
$txtOutputDir.Font = New-UiFont -Size 8.5 -Monospace
$txtOutputDir.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
Set-InputStyle $txtOutputDir
$leftPanel.Controls.Add($txtOutputDir)

$btnBrowseOutput = New-Object System.Windows.Forms.Button
$btnBrowseOutput.Text      = "Browse..."
$btnBrowseOutput.Location  = New-Object System.Drawing.Point(338, 557)
$btnBrowseOutput.Size      = New-Object System.Drawing.Size(87, 26)
$btnBrowseOutput.Anchor    = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$btnBrowseOutput.BackColor = $clrSecBtn
$btnBrowseOutput.ForeColor = $clrSecBtnFg
$btnBrowseOutput.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$btnBrowseOutput.FlatAppearance.BorderSize = 1
$btnBrowseOutput.FlatAppearance.BorderColor = $clrBorder
$btnBrowseOutput.Font      = New-UiFont -Size 8.5 -Style ([System.Drawing.FontStyle]::Bold)
$btnBrowseOutput.Cursor    = [System.Windows.Forms.Cursors]::Hand
$leftPanel.Controls.Add($btnBrowseOutput)

# --- RIGHT PANEL: LIVE PREVIEW & TEST CONTROLS ---
$rightLayout = New-Object System.Windows.Forms.TableLayoutPanel
$rightLayout.Dock = [System.Windows.Forms.DockStyle]::Fill
$rightLayout.ColumnCount = 1
$rightLayout.RowCount = 4
[void]$rightLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$rightLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 64)))
[void]$rightLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$rightLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 36)))
$rightPanel.Controls.Add($rightLayout)

$lblPreviewHead = New-Object System.Windows.Forms.Label
$lblPreviewHead.Text = "LIVE INTERACTIVE PREVIEW"
$lblPreviewHead.Font = New-UiFont -Size 9.5 -Style ([System.Drawing.FontStyle]::Bold)
$lblPreviewHead.ForeColor = $clrTeal
$lblPreviewHead.AutoSize = $true
$lblPreviewHead.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)
$rightLayout.Controls.Add($lblPreviewHead, 0, 0)

# Preview Box Container
$previewOuter = New-Object System.Windows.Forms.Panel
$previewOuter.Dock = [System.Windows.Forms.DockStyle]::Fill
$previewOuter.BackColor = $clrBorder
$previewOuter.Padding = New-Object System.Windows.Forms.Padding(1)
$previewOuter.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 12)
$rightLayout.Controls.Add($previewOuter, 0, 1)

$previewBox = New-Object System.Windows.Forms.Panel
$previewBox.Dock = [System.Windows.Forms.DockStyle]::Fill
$previewBox.BackColor = $clrLog
$previewOuter.Controls.Add($previewBox)

# Embedded Preview Card Form
$previewCard = New-Object System.Windows.Forms.Panel
$previewCard.Size      = New-Object System.Drawing.Size(320, 160)
$previewCard.Location  = New-Object System.Drawing.Point(29, 35)
$previewCard.BackColor = $Config.BgColor
$previewBox.Controls.Add($previewCard)

$previewAccent = New-Object System.Windows.Forms.Panel
$previewAccent.Height    = 4
$previewAccent.Dock      = [System.Windows.Forms.DockStyle]::Top
$previewAccent.BackColor = $Config.AccentColor
$previewCard.Controls.Add($previewAccent)

$previewLabel = New-Object System.Windows.Forms.Label
$previewLabel.Dock      = [System.Windows.Forms.DockStyle]::Fill
$previewLabel.ForeColor = $Config.TextColor
$previewLabel.Font      = New-Object System.Drawing.Font("Segoe UI", 9)
$previewLabel.Padding   = New-Object System.Windows.Forms.Padding(10, 8, 10, 8)
$previewCard.Controls.Add($previewLabel)

# Test Buttons Row
$testRow = New-Object System.Windows.Forms.TableLayoutPanel
$testRow.Dock = [System.Windows.Forms.DockStyle]::Fill
$testRow.AutoSize = $true
$testRow.ColumnCount = 2
$testRow.RowCount = 1
$testRow.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 12)
[void]$testRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 65)))
[void]$testRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 35)))
$rightLayout.Controls.Add($testRow, 0, 2)

$btnTest = New-Object System.Windows.Forms.Button
$btnTest.Text      = "Test Live Overlay on Desktop"
$btnTest.Dock      = [System.Windows.Forms.DockStyle]::Fill
$btnTest.Height    = 36
$btnTest.Margin    = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)
$btnTest.BackColor = $clrSecBtn
$btnTest.ForeColor = $clrSecBtnFg
$btnTest.Font      = New-UiFont -Size 9 -Style ([System.Drawing.FontStyle]::Bold)
$btnTest.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$btnTest.FlatAppearance.BorderSize = 1
$btnTest.FlatAppearance.BorderColor = $clrBorder
$btnTest.Cursor    = [System.Windows.Forms.Cursors]::Hand
$testRow.Controls.Add($btnTest, 0, 0)

$btnCloseTest = New-Object System.Windows.Forms.Button
$btnCloseTest.Text      = "Stop Overlay"
$btnCloseTest.Dock      = [System.Windows.Forms.DockStyle]::Fill
$btnCloseTest.Height    = 36
$btnCloseTest.Margin    = New-Object System.Windows.Forms.Padding(0)
$btnCloseTest.BackColor = $clrDangerBg
$btnCloseTest.ForeColor = $clrDangerFg
$btnCloseTest.Font      = New-UiFont -Size 9 -Style ([System.Drawing.FontStyle]::Bold)
$btnCloseTest.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$btnCloseTest.FlatAppearance.BorderSize = 1
$btnCloseTest.FlatAppearance.BorderColor = $clrDangerBr
$btnCloseTest.Cursor    = [System.Windows.Forms.Cursors]::Hand
$testRow.Controls.Add($btnCloseTest, 1, 0)

# Bundle Artifacts Console
$txtOutputInfo = New-Object System.Windows.Forms.TextBox
$txtOutputInfo.Dock = [System.Windows.Forms.DockStyle]::Fill
$txtOutputInfo.Multiline = $true
$txtOutputInfo.ReadOnly = $true
$txtOutputInfo.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
$txtOutputInfo.BackColor = $clrLog
$txtOutputInfo.ForeColor = $clrTextSec
$txtOutputInfo.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$txtOutputInfo.Font = New-UiFont -Size 8.5 -Monospace
$rightLayout.Controls.Add($txtOutputInfo, 0, 3)

function Update-OutputInfoText {
    param([string]$ExtraLine = '')

    $outPath = $txtOutputDir.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($outPath)) {
        $outPath = $Script:DefaultOutputDir
    }
    $modeNote = if ($Script:IsLocalRepo) {
        'Mode: Local Repository (also syncs src\Start-ITOverlay.ps1 & src\Detect-ITOverlay.ps1).'
    } else {
        'Mode: Self-Contained Fast Execute (caches IntuneWinAppUtil.exe in %LOCALAPPDATA%\IntuneWinAppUtil).'
    }

    $lines = @(
        "EXPORTED BUNDLE ARTIFACTS ($outPath):",
        " - Install-ITOverlay.intunewin",
        " - Detect-ITOverlay.ps1",
        " - Intune-Deployment-Instructions.txt",
        "",
        $modeNote
    )
    if (-not [string]::IsNullOrWhiteSpace($ExtraLine)) {
        $lines += $ExtraLine
    }
    $txtOutputInfo.Text = ($lines -join "`r`n")
}

# Function to Update Preview Card Text & Colors
function Update-Preview {
    $Config.Title       = $txtTitle.Text
    $Config.Phone       = $txtPhone.Text
    $Config.Email       = $txtEmail.Text
    $Config.Hours       = $txtHours.Text
    $Config.FieldOrder  = if ($comboOrder.SelectedIndex -eq 1) { "EmailFirst" } else { "PhoneFirst" }
    $Config.FontFamily  = if ($comboFont.SelectedItem) { $comboFont.SelectedItem } else { "Segoe UI" }
    $Config.Size        = switch ($comboSize.SelectedIndex) {
        1 { "Medium" }
        2 { "Large" }
        default { "Small" }
    }
    $Config.Opacity     = ($trackOpacity.Value / 100.0)
    $Config.Position    = $comboPos.SelectedItem
    $Config.AlwaysOnTop = ($comboLayer.SelectedIndex -eq 1)
    $Config.ShowHost    = $chkHost.Checked
    $Config.ShowUser    = $chkUser.Checked
    $Config.ShowIP      = $chkIP.Checked
    $Config.ShowSerial  = $chkSerial.Checked

    $lblOpacity.Text = "Card Opacity ($($trackOpacity.Value)%):"

    # Color & Card Updates
    $previewCard.BackColor   = $Config.BgColor
    $previewAccent.BackColor = $Config.AccentColor
    $previewLabel.ForeColor  = $Config.TextColor

    switch ($Config.Size) {
        "Medium" {
            $cardW = 350; $cardH = 180
            $pFontSize = 10.0
            $dashSep = "----------------------------------------------------"
        }
        "Large" {
            $cardW = 366; $cardH = 200
            $pFontSize = 11.0
            $dashSep = "------------------------------------------------------------------"
        }
        default { # Small
            $cardW = 320; $cardH = 160
            $pFontSize = 9.0
            $dashSep = "-----------------------------------------------"
        }
    }

    $previewCard.Size = New-Object System.Drawing.Size($cardW, $cardH)
    $px = [Math]::Max(8, [int](($previewBox.ClientSize.Width - $cardW) / 2))
    $py = [Math]::Max(8, [int](($previewBox.ClientSize.Height - $cardH) / 2))
    $previewCard.Location = New-Object System.Drawing.Point($px, $py)

    $previewLabel.Font = try { New-Object System.Drawing.Font($Config.FontFamily, $pFontSize) } catch { New-Object System.Drawing.Font("Segoe UI", $pFontSize) }

    # Build Preview String
    $lines = @()
    $lines += $Config.Title.ToUpper()
    $lines += $dashSep

    if ($Config.FieldOrder -eq "EmailFirst") {
        if (-not [string]::IsNullOrWhiteSpace($Config.Email)) { $lines += "Email:  $($Config.Email)" }
        if (-not [string]::IsNullOrWhiteSpace($Config.Phone)) { $lines += "Phone:  $($Config.Phone)" }
    } else {
        if (-not [string]::IsNullOrWhiteSpace($Config.Phone)) { $lines += "Phone:  $($Config.Phone)" }
        if (-not [string]::IsNullOrWhiteSpace($Config.Email)) { $lines += "Email:  $($Config.Email)" }
    }
    if (-not [string]::IsNullOrWhiteSpace($Config.Hours)) {
        $lines += "Hours:  $($Config.Hours)"
    }
    $lines += ""

    $sysFields = @()
    if ($Config.ShowHost)   { $sysFields += "Host: $env:COMPUTERNAME" }
    if ($Config.ShowUser)   { $sysFields += "User: $env:USERNAME" }
    if ($sysFields.Count -gt 0) { $lines += ($sysFields -join "  |  ") }

    $detailFields = @()
    if ($Config.ShowIP)     { $detailFields += "IP: 192.168.1.50" }
    if ($Config.ShowSerial) { $detailFields += "Serial: ABC12345" }
    if ($detailFields.Count -gt 0) { $lines += ($detailFields -join "  |  ") }

    $previewLabel.Text = ($lines -join "`n")
}

$previewBox.Add_Resize({ Update-Preview })

# Attach Live Update Events
$txtTitle.Add_TextChanged({ Update-Preview })
$txtPhone.Add_TextChanged({ Update-Preview })
$txtEmail.Add_TextChanged({ Update-Preview })
$txtHours.Add_TextChanged({ Update-Preview })
$comboFont.Add_SelectedIndexChanged({ Update-Preview })
$comboOrder.Add_SelectedIndexChanged({ Update-Preview })
$comboSize.Add_SelectedIndexChanged({ Update-Preview })
$trackOpacity.Add_ValueChanged({ Update-Preview })
$comboPos.Add_SelectedIndexChanged({ Update-Preview })
$comboLayer.Add_SelectedIndexChanged({ Update-Preview })
$chkHost.Add_CheckedChanged({ Update-Preview })
$chkUser.Add_CheckedChanged({ Update-Preview })
$chkIP.Add_CheckedChanged({ Update-Preview })
$chkSerial.Add_CheckedChanged({ Update-Preview })
$txtOutputDir.Add_TextChanged({ Update-OutputInfoText })

# Color Pickers
$btnAccent.Add_Click({
    $cd = New-Object System.Windows.Forms.ColorDialog
    $cd.Color = $Config.AccentColor
    if ($cd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $Config.AccentColor = $cd.Color
        $btnAccent.BackColor = $cd.Color
        Update-Preview
    }
})

$btnBg.Add_Click({
    $cd = New-Object System.Windows.Forms.ColorDialog
    $cd.Color = $Config.BgColor
    if ($cd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $Config.BgColor = $cd.Color
        $btnBg.BackColor = $cd.Color
        Update-Preview
    }
})

$btnText.Add_Click({
    $cd = New-Object System.Windows.Forms.ColorDialog
    $cd.Color = $Config.TextColor
    if ($cd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $Config.TextColor = $cd.Color
        $btnText.BackColor = $cd.Color
        Update-Preview
    }
})

$btnBrowseOutput.Add_Click({
    $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
    $fbd.Description = 'Select the output folder for the generated Intune Win32 bundle'
    $fbd.ShowNewFolderButton = $true
    if (-not [string]::IsNullOrWhiteSpace($txtOutputDir.Text) -and (Test-Path -Path $txtOutputDir.Text)) {
        $fbd.SelectedPath = $txtOutputDir.Text.Trim()
    }
    if ($fbd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $txtOutputDir.Text = $fbd.SelectedPath
    }
})

# --- ACTION HANDLERS ---

$btnOpenOutput.Add_Click({
    $outputFolder = $txtOutputDir.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($outputFolder)) {
        $outputFolder = $Script:DefaultOutputDir
    }
    if (-not (Test-Path -Path $outputFolder)) {
        try { $null = New-Item -ItemType Directory -Path $outputFolder -Force -ErrorAction Stop } catch {}
    }
    if (Test-Path -Path $outputFolder) {
        Start-Process -FilePath "explorer.exe" -ArgumentList "`"$outputFolder`""
    }
})

$btnCloseTest.Add_Click({
    try {
        $procs = try { Get-CimInstance -ClassName Win32_Process -Filter "Name='powershell.exe'" -ErrorAction Stop } catch { @() }
        $procs |
            Where-Object { $_.CommandLine -like "*Start-ITOverlay.ps1*" } |
            ForEach-Object { try { Stop-Process -Id $_.ProcessId -Force -ErrorAction Stop } catch {} }

        $lblStatus.Text = "Live test overlay stopped."
        $lblStatus.ForeColor = $clrErr
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Error stopping test overlay:`n`n$_", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
})

$btnTest.Add_Click({
    try {
        # Close any previous live test overlay processes first
        try {
            $procs = try { Get-CimInstance -ClassName Win32_Process -Filter "Name='powershell.exe'" -ErrorAction Stop } catch { @() }
            $procs |
                Where-Object { $_.CommandLine -like "*Start-ITOverlay.ps1*" } |
                ForEach-Object { try { Stop-Process -Id $_.ProcessId -Force -ErrorAction Stop } catch {} }
        } catch {}

        Update-Preview

        $previewDir    = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath 'ITSupportOverlay_Preview'
        $previewScript = Join-Path -Path $previewDir -ChildPath 'Start-ITOverlay.ps1'
        $previewCode   = Get-OverlayStartScriptContent -Config $Config -BuildVersion '0.0.preview'
        Write-Utf8NoBomFile -Path $previewScript -Content $previewCode

        Start-Process -FilePath 'powershell.exe' -ArgumentList "-WindowStyle Hidden -ExecutionPolicy Bypass -File `"$previewScript`"" -WindowStyle Hidden
        $lblStatus.Text = "Live test overlay active on desktop."
        $lblStatus.ForeColor = $clrTeal
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Error testing live overlay:`n`n$_", "Test Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
})

$btnExport.Add_Click({
    try {
        Update-Preview
        $targetOutput = $txtOutputDir.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($targetOutput)) {
            $targetOutput = $Script:DefaultOutputDir
            $txtOutputDir.Text = $targetOutput
        }

        $lblStatus.Text = "Packaging Intune Win32 bundle..."
        $lblStatus.ForeColor = $clrTeal
        $studio.Refresh()

        $result = Invoke-OverlayIntuneBuild -Config $Config -OutputDirectory $targetOutput

        $lblStatus.Text = "SUCCESS! Package, Detection Script & Instructions exported to $($result.OutputDirectory)"
        $lblStatus.ForeColor = $clrOk
        Update-OutputInfoText -ExtraLine ("Last Build: v$($result.BuildVersion) at " + (Get-Date -Format 'dd/MM/yy HH:mm:ss'))

        [System.Windows.Forms.MessageBox]::Show(
            "Custom design saved & Intune Package compiled successfully!`n`nVersion: $($result.BuildVersion)`nOutput Folder Contents:`n  • Install-ITOverlay.intunewin (App Package)`n  • Detect-ITOverlay.ps1 (Intune Custom Detection Script)`n  • Intune-Deployment-Instructions.txt (Install / Uninstall Commands)`n`nOutput Folder Location:`n$($result.OutputDirectory)",
            "Build Success",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
    } catch {
        Write-StudioLog "Export error: $_" 'ERROR'
        $lblStatus.Text = "Error during export: $_"
        $lblStatus.ForeColor = $clrErr
        [System.Windows.Forms.MessageBox]::Show("Error during export:`n`n$_", "Export Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
})

# Initial Render
Update-OutputInfoText
Update-Preview

# Show Application
[System.Windows.Forms.Application]::Run($studio)
