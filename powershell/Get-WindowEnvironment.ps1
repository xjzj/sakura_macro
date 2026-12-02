
param(
    [IntPtr]$Hwnd = [IntPtr]::Zero,

    [string]$OutputDir = ".\WindowEnvironment",

    [switch]$AllTopWindows
)

# ============================================================
# Windows API
# ============================================================

if (-not ([System.Management.Automation.PSTypeName]'WinEnv.Native').Type) {

Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace WinEnv
{
    public class Native
    {
        public delegate bool EnumWindowsProc(IntPtr hwnd, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left, Top, Right, Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            public int X, Y;
        }

        [StructLayout(LayoutKind.Sequential, CharSet=CharSet.Auto)]
        public struct MONITORINFO
        {
            public int cbSize;
            public RECT rcMonitor;
            public RECT rcWork;
            public uint dwFlags;
        }

        [DllImport("user32.dll")]
        public static extern bool EnumWindows(
            EnumWindowsProc callback, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern bool EnumChildWindows(
            IntPtr hwnd, EnumWindowsProc callback, IntPtr lParam);

        [DllImport("user32.dll", CharSet=CharSet.Auto)]
        public static extern int GetWindowText(
            IntPtr hwnd, StringBuilder text, int count);

        [DllImport("user32.dll", CharSet=CharSet.Auto)]
        public static extern int GetClassName(
            IntPtr hwnd, StringBuilder text, int count);

        [DllImport("user32.dll")]
        public static extern bool GetWindowRect(
            IntPtr hwnd, out RECT rect);

        [DllImport("user32.dll")]
        public static extern bool GetClientRect(
            IntPtr hwnd, out RECT rect);

        [DllImport("user32.dll")]
        public static extern bool ClientToScreen(
            IntPtr hwnd, ref POINT point);

        [DllImport("user32.dll")]
        public static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        public static extern IntPtr GetWindowDpiAwarenessContext(
            IntPtr hwnd);

        [DllImport("user32.dll")]
        public static extern int GetAwarenessFromDpiAwarenessContext(
            IntPtr context);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(
            IntPtr hwnd, out uint processId);

        [DllImport("user32.dll")]
        public static extern bool IsWindowVisible(IntPtr hwnd);

        [DllImport("user32.dll")]
        public static extern bool IsWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        public static extern bool IsZoomed(IntPtr hwnd);

        [DllImport("user32.dll")]
        public static extern bool IsIconic(IntPtr hwnd);

        [DllImport("user32.dll")]
        public static extern IntPtr GetParent(IntPtr hwnd);

        [DllImport("user32.dll")]
        public static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);

        [DllImport("user32.dll")]
        public static extern IntPtr MonitorFromWindow(
            IntPtr hwnd, uint flags);

        [DllImport("user32.dll", SetLastError=true)]
        public static extern bool GetMonitorInfo(
            IntPtr monitor, ref MONITORINFO);

        [DllImport("shcore.dll")]
        public static extern int GetDpiForMonitor(
            IntPtr monitor, int dpiType,
            out uint dpiX, out uint dpiY);

        [DllImport("user32.dll")]
        public static extern bool EnumDisplayMonitors(
            IntPtr hdc, IntPtr clip,
            EnumMonitorsProc callback, IntPtr data);

        public delegate bool EnumMonitorsProc(
            IntPtr monitor, IntPtr hdc,
            ref RECT rect, IntPtr data);

        public static string GetText(IntPtr hwnd)
        {
            StringBuilder b = new StringBuilder(1024);
            GetWindowText(hwnd, b, b.Capacity);
            return b.ToString();
        }

        public static string GetClass(IntPtr hwnd)
        {
            StringBuilder b = new StringBuilder(256);
            GetClassName(hwnd, b, b.Capacity);
            return b.ToString();
        }

        public static string GetAwareness(IntPtr hwnd)
        {
            IntPtr ctx = GetWindowDpiAwarenessContext(hwnd);
            int a = GetAwarenessFromDpiAwarenessContext(ctx);

            switch(a)
            {
                case 0: return "DPI Unaware";
                case 1: return "System DPI Aware";
                case 2: return "Per Monitor DPI Aware";
                default: return "Unknown";
            }
        }
    }
}
'@
}

# ============================================================
# Helper
# ============================================================

function Get-WindowRecord {

    param(
        [IntPtr]$Window,
        [IntPtr]$Root
    )

    $rect = New-Object WinEnv.Native+RECT
    $client = New-Object WinEnv.Native+RECT
    $point = New-Object WinEnv.Native+POINT

    [void][WinEnv.Native]::GetWindowRect($Window, [ref]$rect)
    [void][WinEnv.Native]::GetClientRect($Window, [ref]$client)

    $point.X = 0
    $point.Y = 0

    [void][WinEnv.Native]::ClientToScreen(
        $Window, [ref]$point
    )

    $pidValue = [uint32]0

    $tid = [WinEnv.Native]::GetWindowThreadProcessId(
        $Window, [ref]$pidValue
    )

    $dpi = [WinEnv.Native]::GetDpiForWindow($Window)

    $awareness = [WinEnv.Native]::GetAwareness($Window)

    # Convert screen coordinates to root-relative coordinates.
    $rootRect = New-Object WinEnv.Native+RECT

    if ($Window -eq $Root) {
        $rootX = 0
        $rootY = 0
    }
    else {
        [void][WinEnv.Native]::GetWindowRect(
            $Root, [ref]$rootRect
        )

        $rootX = $rect.Left - $rootRect.Left
        $rootY = $rect.Top - $rootRect.Top
    }

    $procName = $null

    try {
        $procName = (Get-Process -Id $pidValue -ErrorAction Stop).ProcessName
    }
    catch {}

    [PSCustomObject]@{
        HWND = ('0x{0:X}' -f $Window.ToInt64())

        ParentHWND = if ($Window -eq $Root) {
            ""
        } else {
            '0x{0:X}' -f (
                [WinEnv.Native]::GetParent($Window).ToInt64()
            )
        }

        PID = $pidValue
        TID = $tid
        ProcessName = $procName

        Title = [WinEnv.Native]::GetText($Window)
        ClassName = [WinEnv.Native]::GetClass($Window)

        DPI = $dpi
        Scale = if ($dpi) {
            [math]::Round($dpi / 96 * 100, 2)
        } else { 0 }

        Awareness = $awareness

        Visible = [WinEnv.Native]::IsWindowVisible($Window)

        Left = $rect.Left
        Top = $rect.Top
        Right = $rect.Right
        Bottom = $rect.Bottom

        Width = $rect.Right - $rect.Left
        Height = $rect.Bottom - $rect.Top

        RelativeX = $rootX
        RelativeY = $rootY

        ClientX = $point.X
        ClientY = $point.Y

        ClientWidth = $client.Right - $client.Left
        ClientHeight = $client.Bottom - $client.Top

        Maximized = [WinEnv.Native]::IsZoomed($Window)
        Minimized = [WinEnv.Native]::IsIconic($Window)
    }
}

# ============================================================
# Windows environment
# ============================================================

$os = Get-CimInstance Win32_OperatingSystem

$cv = Get-ItemProperty `
    'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'

$personalize = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize'
$desktop = 'HKCU:\Control Panel\Desktop'
$access = 'HKCU:\Software\Microsoft\Accessibility'

function Read-Reg {
    param($Path, $Name)

    try {
        (Get-ItemProperty -Path $Path -Name $Name -ErrorAction Stop).$Name
    }
    catch { $null }
}

$environment = [PSCustomObject]@{
    ComputerName = $env:COMPUTERNAME

    Windows = [PSCustomObject]@{
        Caption = $os.Caption
        Version = $os.Version
        Build = $cv.CurrentBuild
        UBR = $cv.UBR
        DisplayVersion = $cv.DisplayVersion
    }

    Theme = [PSCustomObject]@{
        AppsUseLightTheme = Read-Reg $personalize 'AppsUseLightTheme'
        SystemUsesLightTheme = Read-Reg $personalize 'SystemUsesLightTheme'
        EnableTransparency = Read-Reg $personalize 'EnableTransparency'
    }

    FontSmoothing = [PSCustomObject]@{
        FontSmoothing = Read-Reg $desktop 'FontSmoothing'
        FontSmoothingType = Read-Reg $desktop 'FontSmoothingType'
        FontSmoothingGamma = Read-Reg $desktop 'FontSmoothingGamma'
    }

    Accessibility = [PSCustomObject]@{
        TextScaleFactor = Read-Reg $access 'TextScaleFactor'
        HighContrast = Read-Reg $access 'HighContrast'
    }

    Display = @(
        Get-CimInstance Win32_VideoController |
        Select-Object Name,
            CurrentHorizontalResolution,
            CurrentVerticalResolution,
            CurrentRefreshRate,
            DriverVersion
    )
}

# ============================================================
# Enumerate windows
# ============================================================

$script:records = New-Object System.Collections.ArrayList

function Add-WindowRecord {
    param([IntPtr]$Window, [IntPtr]$Root)

    if (-not [WinEnv.Native]::IsWindow($Window)) {
        return
    }

    $record = Get-WindowRecord $Window $Root

    [void]$script:records.Add($record)
}

if ($Hwnd -eq [IntPtr]::Zero) {

    if ($AllTopWindows) {

        $callback = [WinEnv.Native+EnumWindowsProc]{
            param($window, $data)

            Add-WindowRecord $window $window

            [void][WinEnv.Native]::EnumChildWindows(
                $window,
                [WinEnv.Native+EnumWindowsProc]{
                    param($child, $unused)

                    Add-WindowRecord $child $window
                    return $true
                },
                [IntPtr]::Zero
            )

            return $true
        }

        [void][WinEnv.Native]::EnumWindows(
            $callback, [IntPtr]::Zero
        )
    }
    else {
        Write-Host "Please specify -Hwnd or -AllTopWindows"
        return
    }
}
else {

    if (-not [WinEnv.Native]::IsWindow($Hwnd)) {
        throw "Invalid HWND: $Hwnd"
    }

    Add-WindowRecord $Hwnd $Hwnd

    $callback = [WinEnv.Native+EnumWindowsProc]{
        param($child, $unused)

        Add-WindowRecord $child $Hwnd
        return $true
    }

    [void][WinEnv.Native]::EnumChildWindows(
        $Hwnd, $callback, [IntPtr]::Zero
    )
}

# ============================================================
# Save results
# ============================================================

New-Item -ItemType Directory -Path $OutputDir -Force |
    Out-Null

$environment |
    ConvertTo-Json -Depth 8 |
    Set-Content "$OutputDir\Environment.json" -Encoding UTF8

$script:records |
    ConvertTo-Json -Depth 8 |
    Set-Content "$OutputDir\WindowInfo.json" -Encoding UTF8

$script:records |
    Export-Csv "$OutputDir\WindowInfo.csv" `
        -NoTypeInformation -Encoding UTF8

Write-Host ""
Write-Host "Computer: $env:COMPUTERNAME"
Write-Host "Windows: $($cv.DisplayVersion) Build $($cv.CurrentBuild).$($cv.UBR)"
Write-Host "Windows count: $($script:records.Count)"
Write-Host "Output: $OutputDir"
Write-Host ""

$script:records |
    Format-Table HWND, PID, ClassName, DPI, Awareness,
        RelativeX, RelativeY, Width, Height -AutoSize
