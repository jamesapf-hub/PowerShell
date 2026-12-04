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

# --- Load WPF & Dialog Assemblies ---
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms, System.Drawing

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

    $searchRoot = if (-not [string]::IsNullOrWhiteSpace($Script:RootPath)) {
        $Script:RootPath
    } elseif (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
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

function ConvertTo-WpfBrush {
    param([Parameter(Mandatory = $true)][System.Drawing.Color]$Color)
    $mediaColor = [System.Windows.Media.Color]::FromArgb($Color.A, $Color.R, $Color.G, $Color.B)
    $brush = New-Object System.Windows.Media.SolidColorBrush($mediaColor)
    if ($brush.CanFreeze) { $brush.Freeze() }
    return $brush
}

function Get-ContrastWpfBrush {
    param([Parameter(Mandatory = $true)][System.Drawing.Color]$Color)
    $luma = (0.299 * $Color.R) + (0.587 * $Color.G) + (0.114 * $Color.B)
    $fg = if ($luma -ge 150) { '#0F172A' } else { '#F8FAFC' }
    $brush = (New-Object System.Windows.Media.BrushConverter).ConvertFromString($fg)
    if ($brush.CanFreeze) { $brush.Freeze() }
    return $brush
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

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Desktop Overlay Studio v2.1.0"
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

        <Style x:Key="PrimaryCtaStyle" TargetType="Button">
            <Setter Property="Height" Value="32"/>
            <Setter Property="Background" Value="{DynamicResource BrushAccent}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushAccentFg}"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Padding" Value="18,0"/>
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
                            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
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
                            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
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
            <Setter Property="Padding" Value="8,5"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="CaretBrush" Value="{DynamicResource BrushAccent}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Border x:Name="TxtBorder" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="5">
                            <ScrollViewer x:Name="PART_ContentHost"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsKeyboardFocused" Value="True">
                                <Setter TargetName="TxtBorder" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="ComboBoxItem">
            <Setter Property="Background" Value="{DynamicResource BrushCardBg}"/>
            <Setter Property="Foreground" Value="{DynamicResource BrushTextPrimary}"/>
            <Setter Property="Padding" Value="8,6"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBoxItem">
                        <Border x:Name="ItemBorder" Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}">
                            <ContentPresenter/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsHighlighted" Value="True">
                                <Setter TargetName="ItemBorder" Property="Background" Value="{DynamicResource BrushAccentTint}"/>
                            </Trigger>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="ItemBorder" Property="Background" Value="{DynamicResource BrushAccentTint}"/>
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
            <Setter Property="Height" Value="28"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBox">
                        <Grid>
                            <ToggleButton IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}" Focusable="False" ClickMode="Press">
                                <ToggleButton.Template>
                                    <ControlTemplate TargetType="ToggleButton">
                                        <Border x:Name="CmbBorder" Background="{DynamicResource BrushInputBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="5" Padding="8,0,8,0">
                                            <Grid>
                                                <Grid.ColumnDefinitions>
                                                    <ColumnDefinition Width="*"/>
                                                    <ColumnDefinition Width="Auto"/>
                                                </Grid.ColumnDefinitions>
                                                <ContentPresenter Grid.Column="0" Content="{TemplateBinding Content}"/>
                                                <Path Grid.Column="1" VerticalAlignment="Center" Fill="{DynamicResource BrushTextMuted}" Data="M 0 0 L 4 4 L 8 0 Z"/>
                                            </Grid>
                                        </Border>
                                        <ControlTemplate.Triggers>
                                            <Trigger Property="IsMouseOver" Value="True">
                                                <Setter TargetName="CmbBorder" Property="BorderBrush" Value="{DynamicResource BrushAccent}"/>
                                            </Trigger>
                                        </ControlTemplate.Triggers>
                                    </ControlTemplate>
                                </ToggleButton.Template>
                            </ToggleButton>
                            <ContentPresenter IsHitTestVisible="False" Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}" Margin="8,0,24,0" VerticalAlignment="Center" HorizontalAlignment="Left"/>
                            <Popup IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="Slide">
                                <Border MinWidth="{TemplateBinding ActualWidth}" MaxHeight="200" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="5" Margin="0,2,0,0">
                                    <ScrollViewer SnapsToDevicePixels="True">
                                        <ItemsPresenter KeyboardNavigation.DirectionalNavigation="Contained"/>
                                    </ScrollViewer>
                                </Border>
                            </Popup>
                        </Grid>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="CheckBox">
            <Setter Property="Foreground" Value="{DynamicResource BrushTextSecondary}"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
        </Style>
    </Window.Resources>

    <Grid>
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <!-- Band 1: Tool-Only Header + System Theme Toggle -->
        <Border Grid.Row="0" Background="{DynamicResource BrushChromeBar}" BorderBrush="{DynamicResource BrushHairline}" BorderThickness="0,0,0,1" Padding="24,12">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <StackPanel Grid.Column="0" VerticalAlignment="Center">
                    <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                        <TextBlock Text="Desktop Overlay Studio" FontSize="17" FontWeight="SemiBold" Foreground="{DynamicResource BrushTextPrimary}"/>
                        <Border Margin="10,0,0,0" Background="{DynamicResource BrushAccentTint}" BorderBrush="{DynamicResource BrushAccentBorder}" BorderThickness="1" CornerRadius="4" Padding="8,2" VerticalAlignment="Center">
                            <TextBlock Text="v2.1.0" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource BrushAccent}"/>
                        </Border>
                    </StackPanel>
                    <TextBlock Text="Design, live-preview, and compile Intune Win32 (.intunewin) IT support desktop overlays" FontSize="12" Foreground="{DynamicResource BrushTextMuted}" Margin="0,2,0,0"/>
                </StackPanel>
                <Button x:Name="BtnThemeToggle" Grid.Column="1" Style="{StaticResource SecondaryBtnStyle}" VerticalAlignment="Center" ToolTip="Follows Windows system light/dark theme automatically; click to toggle.">
                    <TextBlock x:Name="TxtThemeLabel" Text="Theme: System (Dark)"/>
                </Button>
            </Grid>
        </Border>

        <!-- Band 2: Flush 2-Column Workspace (Zero Scroll) -->
        <Grid Grid.Row="1">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="1.05*"/>
                <ColumnDefinition Width="1"/>
                <ColumnDefinition Width="0.95*"/>
            </Grid.ColumnDefinitions>

            <!-- Left Column: Configuration Inputs -->
            <Border Grid.Column="0" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Margin="20,14,14,14" Padding="16,14">
                <Grid>
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                    </Grid.RowDefinitions>

                    <!-- Section 1 -->
                    <TextBlock Grid.Row="0" Text="1. CONTENT &amp; TYPOGRAPHY" FontSize="11" FontWeight="Bold" Foreground="{DynamicResource BrushAccent}" Margin="0,0,0,8"/>
                    <Grid Grid.Row="1" Margin="0,0,0,10">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="10"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>
                        <Grid.RowDefinitions>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="Auto"/>
                        </Grid.RowDefinitions>

                        <StackPanel Grid.Row="0" Grid.Column="0" Margin="0,0,0,6">
                            <TextBlock Text="Header Title" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,0,3"/>
                            <TextBox x:Name="TxtTitle"/>
                        </StackPanel>
                        <StackPanel Grid.Row="0" Grid.Column="2" Margin="0,0,0,6">
                            <TextBlock Text="Support Phone" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,0,3"/>
                            <TextBox x:Name="TxtPhone"/>
                        </StackPanel>

                        <StackPanel Grid.Row="1" Grid.Column="0" Margin="0,0,0,6">
                            <TextBlock Text="Support Email" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,0,3"/>
                            <TextBox x:Name="TxtEmail"/>
                        </StackPanel>
                        <StackPanel Grid.Row="1" Grid.Column="2" Margin="0,0,0,6">
                            <TextBlock Text="Support Hours" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,0,3"/>
                            <TextBox x:Name="TxtHours"/>
                        </StackPanel>

                        <StackPanel Grid.Row="2" Grid.Column="0">
                            <TextBlock Text="Overlay Font" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,0,3"/>
                            <ComboBox x:Name="CmbFont">
                                <ComboBoxItem Content="Segoe UI"/>
                                <ComboBoxItem Content="Consolas"/>
                                <ComboBoxItem Content="Tahoma"/>
                            </ComboBox>
                        </StackPanel>
                        <StackPanel Grid.Row="2" Grid.Column="2">
                            <TextBlock Text="Field Order" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,0,3"/>
                            <ComboBox x:Name="CmbOrder">
                                <ComboBoxItem Content="Phone First (Phone then Email)"/>
                                <ComboBoxItem Content="Email First (Email then Phone)"/>
                            </ComboBox>
                        </StackPanel>
                    </Grid>

                    <!-- Section 2 -->
                    <TextBlock Grid.Row="2" Text="2. THEME COLORS &amp; OPACITY" FontSize="11" FontWeight="Bold" Foreground="{DynamicResource BrushAccent}" Margin="0,2,0,8"/>
                    <Grid Grid.Row="3" Margin="0,0,0,10">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="8"/>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="8"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>
                        <Grid.RowDefinitions>
                            <RowDefinition Height="Auto"/>
                            <RowDefinition Height="Auto"/>
                        </Grid.RowDefinitions>

                        <Button x:Name="BtnAccent" Grid.Row="0" Grid.Column="0" Height="28" Content="Accent Color" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" FontSize="11.5" FontWeight="SemiBold" Cursor="Hand"/>
                        <Button x:Name="BtnBg" Grid.Row="0" Grid.Column="2" Height="28" Content="Background" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" FontSize="11.5" FontWeight="SemiBold" Cursor="Hand"/>
                        <Button x:Name="BtnText" Grid.Row="0" Grid.Column="4" Height="28" Content="Text Color" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" FontSize="11.5" FontWeight="SemiBold" Cursor="Hand"/>

                        <Grid Grid.Row="1" Grid.ColumnSpan="5" Margin="0,8,0,0">
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="Auto"/>
                                <ColumnDefinition Width="*"/>
                            </Grid.ColumnDefinitions>
                            <TextBlock x:Name="LblOpacity" Grid.Column="0" Text="Card Opacity (92%):" FontSize="12" Foreground="{DynamicResource BrushTextSecondary}" VerticalAlignment="Center" Margin="0,0,12,0"/>
                            <Slider x:Name="SliderOpacity" Grid.Column="1" Minimum="60" Maximum="100" Value="92" IsSnapToTickEnabled="True" TickFrequency="1" VerticalAlignment="Center"/>
                        </Grid>
                    </Grid>

                    <!-- Section 3 -->
                    <TextBlock Grid.Row="4" Text="3. PLACEMENT, SIZING &amp; Z-ORDER" FontSize="11" FontWeight="Bold" Foreground="{DynamicResource BrushAccent}" Margin="0,2,0,8"/>
                    <Grid Grid.Row="5" Margin="0,0,0,10">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="8"/>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="8"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0">
                            <TextBlock Text="Screen Corner" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,0,3"/>
                            <ComboBox x:Name="CmbPos">
                                <ComboBoxItem Content="BottomRight"/>
                                <ComboBoxItem Content="TopRight"/>
                                <ComboBoxItem Content="BottomLeft"/>
                                <ComboBoxItem Content="TopLeft"/>
                            </ComboBox>
                        </StackPanel>
                        <StackPanel Grid.Column="2">
                            <TextBlock Text="Widget Size" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,0,3"/>
                            <ComboBox x:Name="CmbSize">
                                <ComboBoxItem Content="Small (310 x 160 px)"/>
                                <ComboBoxItem Content="Medium (380 x 200 px)"/>
                                <ComboBoxItem Content="Large (460 x 240 px)"/>
                            </ComboBox>
                        </StackPanel>
                        <StackPanel Grid.Column="4">
                            <TextBlock Text="Z-Order Layer" FontSize="11.5" Foreground="{DynamicResource BrushTextMuted}" Margin="0,0,0,3"/>
                            <ComboBox x:Name="CmbLayer">
                                <ComboBoxItem Content="Desktop Background (Behind Apps)"/>
                                <ComboBoxItem Content="Always On Top"/>
                            </ComboBox>
                        </StackPanel>
                    </Grid>

                    <!-- Section 4 -->
                    <TextBlock Grid.Row="6" Text="4. VISIBLE DIAGNOSTIC FIELDS" FontSize="11" FontWeight="Bold" Foreground="{DynamicResource BrushAccent}" Margin="0,2,0,8"/>
                    <Grid Grid.Row="7" Margin="0,0,0,10">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>
                        <CheckBox x:Name="ChkHost" Grid.Column="0" Content="Host Name" IsChecked="True"/>
                        <CheckBox x:Name="ChkUser" Grid.Column="1" Content="User Name" IsChecked="True"/>
                        <CheckBox x:Name="ChkIP" Grid.Column="2" Content="IPv4 Address" IsChecked="True"/>
                        <CheckBox x:Name="ChkSerial" Grid.Column="3" Content="Serial Number" IsChecked="True"/>
                    </Grid>

                    <!-- Section 5 -->
                    <TextBlock Grid.Row="8" Text="5. OUTPUT FOLDER" FontSize="11" FontWeight="Bold" Foreground="{DynamicResource BrushAccent}" Margin="0,2,0,6"/>
                    <Grid Grid.Row="9">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="Auto"/>
                        </Grid.ColumnDefinitions>
                        <TextBox x:Name="TxtOutputDir" Grid.Column="0" FontFamily="Cascadia Mono, Consolas" Margin="0,0,8,0"/>
                        <Button x:Name="BtnBrowseOutput" Grid.Column="1" Style="{StaticResource SecondaryBtnStyle}" Content="Browse..." Height="28"/>
                    </Grid>
                </Grid>
            </Border>

            <!-- 1px Hairline Divider -->
            <Border Grid.Column="1" Background="{DynamicResource BrushHairline}"/>

            <!-- Right Column: Live Preview + Test Controls + Artifacts Console -->
            <Border Grid.Column="2" Background="{DynamicResource BrushCardBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="8" Margin="14,14,20,14" Padding="16,14">
                <Grid>
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="1.35*"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="0.85*"/>
                    </Grid.RowDefinitions>

                    <TextBlock Grid.Row="0" Text="LIVE INTERACTIVE PREVIEW" FontSize="11" FontWeight="Bold" Foreground="{DynamicResource BrushAccent}" Margin="0,0,0,8"/>

                    <Border x:Name="PreviewStage" Grid.Row="1" Background="{DynamicResource BrushLogBg}" BorderBrush="{DynamicResource BrushCardBorder}" BorderThickness="1" CornerRadius="6" Padding="12" Margin="0,0,0,10">
                        <Border x:Name="PreviewCard" Width="310" Height="160" HorizontalAlignment="Center" VerticalAlignment="Center" CornerRadius="4" ClipToBounds="True">
                            <Grid>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="4"/>
                                    <RowDefinition Height="*"/>
                                </Grid.RowDefinitions>
                                <Border x:Name="PreviewAccent" Grid.Row="0"/>
                                <TextBlock x:Name="PreviewText" Grid.Row="1" Padding="12,10" TextWrapping="NoWrap"/>
                            </Grid>
                        </Border>
                    </Border>

                    <Grid Grid.Row="2" Margin="0,0,0,10">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="1.6*"/>
                            <ColumnDefinition Width="10"/>
                            <ColumnDefinition Width="1*"/>
                        </Grid.ColumnDefinitions>
                        <Button x:Name="BtnTest" Grid.Column="0" Style="{StaticResource SecondaryBtnStyle}" Content="Test Live Overlay on Desktop"/>
                        <Button x:Name="BtnCloseTest" Grid.Column="2" Style="{StaticResource DangerBtnStyle}" Content="Stop Overlay"/>
                    </Grid>

                    <TextBlock Grid.Row="3" Text="BUNDLE ARTIFACTS &amp; CONSOLE" FontSize="11" FontWeight="Bold" Foreground="{DynamicResource BrushAccent}" Margin="0,0,0,6"/>

                    <TextBox x:Name="TxtOutputInfo" Grid.Row="4" IsReadOnly="True" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" FontFamily="Cascadia Mono, Consolas" FontSize="11.5" Background="{DynamicResource BrushLogBg}" BorderBrush="{DynamicResource BrushCardBorder}" Foreground="{DynamicResource BrushTextSecondary}" Padding="10,8" VerticalContentAlignment="Top"/>
                </Grid>
            </Border>
        </Grid>

        <!-- Band 3: Single-Row Footer (Left Status | Right Horizontal Cluster) -->
        <Border Grid.Row="2" Background="{DynamicResource BrushChromeBar}" BorderBrush="{DynamicResource BrushHairline}" BorderThickness="0,1,0,0" Padding="24,12">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBlock x:Name="TxtStatus" Grid.Column="0" VerticalAlignment="Center" Foreground="{DynamicResource BrushTextMuted}" FontSize="12" TextTrimming="CharacterEllipsis" Margin="0,0,16,0" Text="Ready. Adjust overlay properties and export to Intune."/>
                <StackPanel Grid.Column="1" Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
                    <Button x:Name="BtnOpenOutput" Style="{StaticResource SecondaryBtnStyle}" Content="Open Output Folder" Margin="0,0,10,0"/>
                    <Button x:Name="BtnExport" Style="{StaticResource PrimaryCtaStyle}" Content="Export and Build Intune Package"/>
                </StackPanel>
            </Grid>
        </Border>
    </Grid>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [System.Windows.Markup.XamlReader]::Load($reader)
Initialize-StandardGuiWindow -Window $window

# Map controls
$btnThemeToggle  = $window.FindName('BtnThemeToggle')
$txtThemeLabel   = $window.FindName('TxtThemeLabel')
$txtTitle        = $window.FindName('TxtTitle')
$txtPhone        = $window.FindName('TxtPhone')
$txtEmail        = $window.FindName('TxtEmail')
$txtHours        = $window.FindName('TxtHours')
$cmbFont         = $window.FindName('CmbFont')
$cmbOrder        = $window.FindName('CmbOrder')
$btnAccent       = $window.FindName('BtnAccent')
$btnBg           = $window.FindName('BtnBg')
$btnText         = $window.FindName('BtnText')
$lblOpacity      = $window.FindName('LblOpacity')
$sliderOpacity   = $window.FindName('SliderOpacity')
$cmbPos          = $window.FindName('CmbPos')
$cmbSize         = $window.FindName('CmbSize')
$cmbLayer        = $window.FindName('CmbLayer')
$chkHost         = $window.FindName('ChkHost')
$chkUser         = $window.FindName('ChkUser')
$chkIP           = $window.FindName('ChkIP')
$chkSerial       = $window.FindName('ChkSerial')
$txtOutputDir    = $window.FindName('TxtOutputDir')
$btnBrowseOutput = $window.FindName('BtnBrowseOutput')
$previewCard     = $window.FindName('PreviewCard')
$previewAccent   = $window.FindName('PreviewAccent')
$previewText     = $window.FindName('PreviewText')
$btnTest         = $window.FindName('BtnTest')
$btnCloseTest    = $window.FindName('BtnCloseTest')
$txtOutputInfo   = $window.FindName('TxtOutputInfo')
$txtStatus       = $window.FindName('TxtStatus')
$btnOpenOutput   = $window.FindName('BtnOpenOutput')
$btnExport       = $window.FindName('BtnExport')

# Initialize values
$txtTitle.Text       = $Config.Title
$txtPhone.Text       = $Config.Phone
$txtEmail.Text       = $Config.Email
$txtHours.Text       = $Config.Hours
$cmbFont.SelectedIndex  = 0
$cmbOrder.SelectedIndex = 0
$cmbPos.SelectedIndex   = 0
$cmbSize.SelectedIndex  = 0
$cmbLayer.SelectedIndex = 0
$txtOutputDir.Text   = $Script:DefaultOutputDir

function Update-ColorSwatches {
    $btnAccent.Background = ConvertTo-WpfBrush -Color $Config.AccentColor
    $btnAccent.Foreground = Get-ContrastWpfBrush -Color $Config.AccentColor
    $btnBg.Background     = ConvertTo-WpfBrush -Color $Config.BgColor
    $btnBg.Foreground     = Get-ContrastWpfBrush -Color $Config.BgColor
    $btnText.Background   = ConvertTo-WpfBrush -Color $Config.TextColor
    $btnText.Foreground   = Get-ContrastWpfBrush -Color $Config.TextColor
}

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

function Update-Preview {
    $Config.Title       = $txtTitle.Text
    $Config.Phone       = $txtPhone.Text
    $Config.Email       = $txtEmail.Text
    $Config.Hours       = $txtHours.Text
    $Config.FieldOrder  = if ($cmbOrder.SelectedIndex -eq 1) { "EmailFirst" } else { "PhoneFirst" }
    $fontChoice = if ($cmbFont.SelectedItem -is [System.Windows.Controls.ComboBoxItem]) { [string]$cmbFont.SelectedItem.Content } else { "Segoe UI" }
    $Config.FontFamily  = $fontChoice
    $Config.Size        = switch ($cmbSize.SelectedIndex) {
        1 { "Medium" }
        2 { "Large" }
        default { "Small" }
    }
    $opacityPct = [int][Math]::Round($sliderOpacity.Value)
    $Config.Opacity     = ($opacityPct / 100.0)
    $posChoice = if ($cmbPos.SelectedItem -is [System.Windows.Controls.ComboBoxItem]) { [string]$cmbPos.SelectedItem.Content } else { "BottomRight" }
    $Config.Position    = $posChoice
    $Config.AlwaysOnTop = ($cmbLayer.SelectedIndex -eq 1)
    $Config.ShowHost    = ($chkHost.IsChecked -eq $true)
    $Config.ShowUser    = ($chkUser.IsChecked -eq $true)
    $Config.ShowIP      = ($chkIP.IsChecked -eq $true)
    $Config.ShowSerial  = ($chkSerial.IsChecked -eq $true)

    $lblOpacity.Text = "Card Opacity ($opacityPct%):"

    $previewCard.Background   = ConvertTo-WpfBrush -Color $Config.BgColor
    $previewCard.Opacity      = $Config.Opacity
    $previewAccent.Background = ConvertTo-WpfBrush -Color $Config.AccentColor
    $previewText.Foreground   = ConvertTo-WpfBrush -Color $Config.TextColor

    switch ($Config.Size) {
        "Medium" {
            $cardW = 350; $cardH = 180
            $pFontSize = 12.5
            $dashSep = "----------------------------------------------------"
        }
        "Large" {
            $cardW = 380; $cardH = 200
            $pFontSize = 13.5
            $dashSep = "----------------------------------------------------------"
        }
        default {
            $cardW = 310; $cardH = 160
            $pFontSize = 11.5
            $dashSep = "-----------------------------------------------"
        }
    }

    $previewCard.Width  = $cardW
    $previewCard.Height = $cardH
    $previewText.FontFamily = New-Object System.Windows.Media.FontFamily ($Config.FontFamily)
    $previewText.FontSize   = $pFontSize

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

    $previewText.Text = ($lines -join "`n")
}

# Theme initialization + live Windows light/dark tracking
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

# Attach live update events
$txtTitle.Add_TextChanged({ Update-Preview })
$txtPhone.Add_TextChanged({ Update-Preview })
$txtEmail.Add_TextChanged({ Update-Preview })
$txtHours.Add_TextChanged({ Update-Preview })
$cmbFont.Add_SelectionChanged({ Update-Preview })
$cmbOrder.Add_SelectionChanged({ Update-Preview })
$cmbPos.Add_SelectionChanged({ Update-Preview })
$cmbSize.Add_SelectionChanged({ Update-Preview })
$cmbLayer.Add_SelectionChanged({ Update-Preview })
$sliderOpacity.Add_ValueChanged({ Update-Preview })
$chkHost.Add_Checked({ Update-Preview });   $chkHost.Add_Unchecked({ Update-Preview })
$chkUser.Add_Checked({ Update-Preview });   $chkUser.Add_Unchecked({ Update-Preview })
$chkIP.Add_Checked({ Update-Preview });     $chkIP.Add_Unchecked({ Update-Preview })
$chkSerial.Add_Checked({ Update-Preview }); $chkSerial.Add_Unchecked({ Update-Preview })
$txtOutputDir.Add_TextChanged({ Update-OutputInfoText })

# Color pickers
$btnAccent.Add_Click({
    $cd = New-Object System.Windows.Forms.ColorDialog
    $cd.Color = $Config.AccentColor
    if ($cd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $Config.AccentColor = $cd.Color
        Update-ColorSwatches
        Update-Preview
    }
})

$btnBg.Add_Click({
    $cd = New-Object System.Windows.Forms.ColorDialog
    $cd.Color = $Config.BgColor
    if ($cd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $Config.BgColor = $cd.Color
        Update-ColorSwatches
        Update-Preview
    }
})

$btnText.Add_Click({
    $cd = New-Object System.Windows.Forms.ColorDialog
    $cd.Color = $Config.TextColor
    if ($cd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $Config.TextColor = $cd.Color
        Update-ColorSwatches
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

# Action handlers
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

        $txtStatus.Text = "Live test overlay stopped."
        $txtStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushErr')
    } catch {
        [System.Windows.MessageBox]::Show("Error stopping test overlay:`n`n$_", "Error", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error) | Out-Null
    }
})

$btnTest.Add_Click({
    try {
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
        $txtStatus.Text = "Live test overlay active on desktop."
        $txtStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushAccent')
    } catch {
        [System.Windows.MessageBox]::Show("Error testing live overlay:`n`n$_", "Test Error", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error) | Out-Null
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

        $txtStatus.Text = "Packaging Intune Win32 bundle..."
        $txtStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushAccent')
        $window.Dispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::Render)

        $result = Invoke-OverlayIntuneBuild -Config $Config -OutputDirectory $targetOutput

        $txtStatus.Text = "SUCCESS! Package, Detection Script & Instructions exported to $($result.OutputDirectory)"
        $txtStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushOk')
        Update-OutputInfoText -ExtraLine ("Last Build: v$($result.BuildVersion) at " + (Get-Date -Format 'dd/MM/yy HH:mm:ss'))

        [System.Windows.MessageBox]::Show(
            "Custom design saved & Intune Package compiled successfully!`n`nVersion: $($result.BuildVersion)`nOutput Folder Contents:`n  - Install-ITOverlay.intunewin (App Package)`n  - Detect-ITOverlay.ps1 (Intune Custom Detection Script)`n  - Intune-Deployment-Instructions.txt (5-Step Deployment Guide)`n`nOutput Folder Location:`n$($result.OutputDirectory)",
            "Build Success",
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Information
        ) | Out-Null
    } catch {
        Write-StudioLog "Export error: $_" 'ERROR'
        $txtStatus.Text = "Error during export: $_"
        $txtStatus.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'BrushErr')
        [System.Windows.MessageBox]::Show("Error during export:`n`n$_", "Export Error", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error) | Out-Null
    }
})

# Initial render
Update-ColorSwatches
Update-OutputInfoText
Update-Preview

# Show WPF Studio
$window.ShowDialog() | Out-Null
