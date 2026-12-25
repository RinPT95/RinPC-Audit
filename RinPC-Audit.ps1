<#
.SYNOPSIS
    He thong Kiem tra, Nghiem thu Phan cung, Ban quyen Phan mem & Quet Bao mat May tinh Toan dien
.DESCRIPTION
    Ho tro Windows PowerShell 5.1, PowerShell 7+ va CMD.
    1. Chay Offline qua file .ps1 hoac CHAY_KIEM_TRA_MAY_1CLICK.bat
    2. Chay Online truc tiep 1 lenh qua CMD / PowerShell (irm rinpt95.github.io/pc|iex)
    3. Xuat Bien ban Nghiem thu hoan chinh ra Microsoft Word (.docx OpenXML, khong can cai san Office)
.NOTES
    Copyright : Copyright (C) - Tien Pham - BQLDA DTXD Cong trinh Nong Nghiep TP Dong Nai
#>
[CmdletBinding()]
param(
    [ValidateSet(
        "Interactive",
        "1", "2", "3", "4", "5", "6", "7", "8", "9",
        "HardwareFull", "CoreUpgrade", "StorageGpuDevices",
        "LicenseAudit", "SecurityQuick", "SecurityDeep",
        "FullAll", "ExportWord", "Uninstall"
    )]
    [string]$Mode = "Interactive",
    [switch]$ExportWord,
    [string]$OutputPath = "",
    [switch]$AutoElevate,
    [switch]$NoElevate,
    [switch]$OpenReport,
    [switch]$SelfTest,
    [string]$SourceUrl = "https://raw.githubusercontent.com/RinPT95/RinPC-Audit/main/RinPC-Audit.ps1"
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = "Continue"

# ---------------------------------------------------------------------------
# 1. RUNTIME UNICODE DECODER & CONSOLE UTF-8 ENGINE (100% PS 5.1 & PS 7 SAFE)
# ---------------------------------------------------------------------------
function U {
    param([AllowNull()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return "" }
    return [regex]::Replace($Text, '\\u([0-9A-Fa-f]{4})', {
        param($m)
        [char][int]("0x" + $m.Groups[1].Value)
    })
}

$Script:IsWindowsOs = ([System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT)

function Enable-Win32ConsoleUtf8AndFont {
    param([switch]$CompileOnly)
    if ((-not $Script:IsWindowsOs) -and (-not $CompileOnly)) { return }
    $cs = @"
using System;
using System.Runtime.InteropServices;

public static class RinWin32Console {
    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool SetConsoleOutputCP(uint wCodePageID);

    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool SetConsoleCP(uint wCodePageID);

    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern IntPtr GetStdHandle(int nStdHandle);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    public static extern IntPtr CreateFileW(
        string lpFileName,
        uint dwDesiredAccess,
        uint dwShareMode,
        IntPtr lpSecurityAttributes,
        uint dwCreationDisposition,
        uint dwFlagsAndAttributes,
        IntPtr hTemplateFile);

    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool CloseHandle(IntPtr hObject);

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct CONSOLE_FONT_INFOEX {
        public uint cbSize;
        public uint nFont;
        public short dwFontSizeX;
        public short dwFontSizeY;
        public uint FontFamily;
        public uint FontWeight;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
        public string FaceName;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    public static extern bool GetCurrentConsoleFontEx(IntPtr hConsoleOutput, bool bMaximumWindow, ref CONSOLE_FONT_INFOEX lpConsoleCurrentFontEx);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    public static extern bool SetCurrentConsoleFontEx(IntPtr hConsoleOutput, bool bMaximumWindow, ref CONSOLE_FONT_INFOEX lpConsoleCurrentFontEx);

    public static void ConfigureUtf8AndVietnameseFont() {
        try {
            SetConsoleOutputCP(65001);
            SetConsoleCP(65001);
        } catch { }

        IntPtr hConOut = IntPtr.Zero;
        bool closeHandle = false;
        try {
            hConOut = CreateFileW("CONOUT$", 0xC0000000u, 3u, IntPtr.Zero, 3u, 0u, IntPtr.Zero);
            if (hConOut != IntPtr.Zero && hConOut != new IntPtr(-1)) {
                closeHandle = true;
            } else {
                hConOut = GetStdHandle(-11);
            }
            if (hConOut == IntPtr.Zero || hConOut == new IntPtr(-1)) {
                return;
            }

            CONSOLE_FONT_INFOEX cur = new CONSOLE_FONT_INFOEX();
            cur.cbSize = (uint)Marshal.SizeOf(typeof(CONSOLE_FONT_INFOEX));
            short targetY = 16;
            string currentFace = "";
            bool isTrueType = false;
            if (GetCurrentConsoleFontEx(hConOut, false, ref cur)) {
                if (cur.FaceName != null) { currentFace = cur.FaceName.Trim(); }
                isTrueType = ((cur.FontFamily & 4u) != 0u);
                if (cur.dwFontSizeY >= 14 && cur.dwFontSizeY <= 48) {
                    targetY = cur.dwFontSizeY;
                }
            }

            bool alreadyGood = isTrueType && (
                currentFace.Equals("Consolas", StringComparison.OrdinalIgnoreCase) ||
                currentFace.StartsWith("Cascadia", StringComparison.OrdinalIgnoreCase) ||
                currentFace.StartsWith("Courier New", StringComparison.OrdinalIgnoreCase) ||
                currentFace.StartsWith("JetBrains", StringComparison.OrdinalIgnoreCase)
            );

            if (!alreadyGood) {
                CONSOLE_FONT_INFOEX info = new CONSOLE_FONT_INFOEX();
                info.cbSize = (uint)Marshal.SizeOf(typeof(CONSOLE_FONT_INFOEX));
                info.nFont = 0;
                info.dwFontSizeX = 0;
                info.dwFontSizeY = targetY;
                info.FontFamily = 54u;
                info.FontWeight = 400u;
                info.FaceName = "Consolas";
                if (!SetCurrentConsoleFontEx(hConOut, false, ref info)) {
                    info.FaceName = "Courier New";
                    SetCurrentConsoleFontEx(hConOut, false, ref info);
                }
            }
        } catch {
        } finally {
            if (closeHandle && hConOut != IntPtr.Zero && hConOut != new IntPtr(-1)) {
                CloseHandle(hConOut);
            }
        }
    }
}
"@
    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        if (-not ("RinWin32Console" -as [type])) {
            Add-Type -TypeDefinition $cs -ErrorAction SilentlyContinue | Out-Null
        }
        if ((-not $CompileOnly) -and $Script:IsWindowsOs -and ("RinWin32Console" -as [type])) {
            [RinWin32Console]::ConfigureUtf8AndVietnameseFont()
        }
    } catch {
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

function Initialize-ConsoleUtf8 {
    Enable-Win32ConsoleUtf8AndFont
    try {
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        [Console]::OutputEncoding = $utf8NoBom
        [Console]::InputEncoding  = $utf8NoBom
        $global:OutputEncoding    = $utf8NoBom
    } catch {
    }
    try {
        if ($Host -and $Host.UI -and $Host.UI.RawUI) {
            $Host.UI.RawUI.WindowTitle = (U "H\u1EC7 th\u1ED1ng Ki\u1EC3m tra, Nghi\u1EC7m thu & B\u1EA3o m\u1EADt M\u00E1y t\u00EDnh To\u00E0n di\u1EC7n")
        }
    } catch {
    }
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    } catch {
    }
}

Initialize-ConsoleUtf8

$Script:CopyrightText  = U "Copyright \u00A9 - Ti\u1EBFn Ph\u1EA1m - BQLDA \u0110TXD C\u00F4ng tr\u00ECnh N\u00F4ng Nghi\u1EC7p TP \u0110\u1ED3ng Nai"
$Script:AuthorOrg      = U "Ti\u1EBFn Ph\u1EA1m - BQLDA \u0110TXD C\u00F4ng tr\u00ECnh N\u00F4ng Nghi\u1EC7p TP \u0110\u1ED3ng Nai"
$Script:RootScriptText = ""
if ($MyInvocation.MyCommand -and $MyInvocation.MyCommand.ScriptBlock) {
    $Script:RootScriptText = $MyInvocation.MyCommand.ScriptBlock.ToString()
}
$Script:AuditCache    = @{
    CollectedAt   = $null
    System        = $null
    Cpu           = $null
    Board         = $null
    Ram           = $null
    Storage       = $null
    Gpu           = $null
    Peripherals   = $null
    Licenses      = $null
    Security      = $null
    LastWordPath  = ""
}

# ---------------------------------------------------------------------------
# 2. PRIVILEGE & SELF-ELEVATION ENGINE (LOCAL FILE + IRM | IEX STREAMING)
# ---------------------------------------------------------------------------
function Test-IsAdministrator {
    if (-not $Script:IsWindowsOs) {
        return $false
    }
    try {
        $identity  = [Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object Security.Principal.WindowsPrincipal($identity)
        return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch {
        return $false
    }
}

function Enable-HighestProcessPrivileges {
    if (-not $Script:IsWindowsOs) { return $false }
    if (-not (Test-IsAdministrator)) { return $false }

    $csharp = @"
using System;
using System.Runtime.InteropServices;

public static class RinTokenPrivilege {
    [DllImport("advapi32.dll", ExactSpelling = true, SetLastError = true)]
    internal static extern bool AdjustTokenPrivileges(IntPtr htok, bool disall, ref TokPriv1Luid newst, int len, IntPtr prev, IntPtr relen);

    [DllImport("advapi32.dll", ExactSpelling = true, SetLastError = true)]
    internal static extern bool OpenProcessToken(IntPtr h, int acc, ref IntPtr phtok);

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    internal static extern bool LookupPrivilegeValue(string host, string name, ref long pluid);

    [DllImport("kernel32.dll", ExactSpelling = true)]
    internal static extern IntPtr GetCurrentProcess();

    [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
    internal static extern bool CloseHandle(IntPtr hObject);

    [StructLayout(LayoutKind.Sequential, Pack = 1)]
    internal struct TokPriv1Luid {
        public int Count;
        public long Luid;
        public int Attr;
    }

    internal const int SE_PRIVILEGE_ENABLED = 0x00000002;
    internal const int TOKEN_QUERY = 0x00000008;
    internal const int TOKEN_ADJUST_PRIVILEGES = 0x00000020;

    public static bool EnablePrivilege(string privilege) {
        IntPtr hTok = IntPtr.Zero;
        try {
            if (!OpenProcessToken(GetCurrentProcess(), TOKEN_ADJUST_PRIVILEGES | TOKEN_QUERY, ref hTok)) {
                return false;
            }
            TokPriv1Luid tp = new TokPriv1Luid();
            tp.Count = 1;
            tp.Luid = 0;
            tp.Attr = SE_PRIVILEGE_ENABLED;
            if (!LookupPrivilegeValue(null, privilege, ref tp.Luid)) {
                return false;
            }
            return AdjustTokenPrivileges(hTok, false, ref tp, 0, IntPtr.Zero, IntPtr.Zero);
        } catch {
            return false;
        } finally {
            if (hTok != IntPtr.Zero) { CloseHandle(hTok); }
        }
    }
}
"@
    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        if (-not ("RinTokenPrivilege" -as [type])) {
            Add-Type -TypeDefinition $csharp -ErrorAction SilentlyContinue | Out-Null
        }
        $ok1 = [RinTokenPrivilege]::EnablePrivilege("SeBackupPrivilege")
        $ok2 = [RinTokenPrivilege]::EnablePrivilege("SeSecurityPrivilege")
        $ok3 = [RinTokenPrivilege]::EnablePrivilege("SeDebugPrivilege")
        return ($ok1 -or $ok2 -or $ok3)
    } catch {
        return $false
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

$Script:HasBackupPrivilege = Enable-HighestProcessPrivileges

function Request-AdminElevation {
    param(
        [string]$ResumeMode = "Interactive",
        [switch]$ResumeExportWord
    )
    if (-not $Script:IsWindowsOs) { return $false }
    if (Test-IsAdministrator) { return $true }
    if ($NoElevate) { return $false }

    $targetScript = $PSCommandPath
    if ([string]::IsNullOrWhiteSpace($targetScript) -or (-not (Test-Path -LiteralPath $targetScript))) {
        $tempDir = [System.IO.Path]::GetTempPath()
        $targetScript = Join-Path $tempDir "RinPC-Audit-Elevated.ps1"
        $saved = $false
        if (-not [string]::IsNullOrWhiteSpace($Script:RootScriptText) -and $Script:RootScriptText.Length -gt 1024) {
            try {
                $utf8Bom = New-Object System.Text.UTF8Encoding($true)
                [System.IO.File]::WriteAllText($targetScript, $Script:RootScriptText, $utf8Bom)
                $saved = $true
            } catch {
                $saved = $false
            }
        }
        if (-not $saved) {
            try {
                Write-Host (U "  [*] \u0110ang t\u1EA3i b\u1EA3n bootstrap n\u00E2ng quy\u1EC1n Admin an to\u00E0n t\u1EEB GitHub...") -ForegroundColor Cyan
                $resp = Invoke-WebRequest -Uri $SourceUrl -UseBasicParsing -TimeoutSec 20 -ErrorAction Stop
                $contentText = ""
                if ($resp.Content -is [byte[]]) {
                    $contentText = [System.Text.Encoding]::UTF8.GetString($resp.Content)
                } else {
                    $contentText = [string]$resp.Content
                }
                $utf8Bom = New-Object System.Text.UTF8Encoding($true)
                [System.IO.File]::WriteAllText($targetScript, $contentText, $utf8Bom)
                $saved = $true
            } catch {
                Write-Host (U "  [!] Kh\u00F4ng th\u1EC3 t\u1EA3i b\u1EA3n bootstrap Admin t\u1EEB Internet: $($_.Exception.Message)") -ForegroundColor Yellow
                return $false
            }
        }
    }

    $argList = @(
        "-NoProfile",
        "-ExecutionPolicy", "Bypass",
        "-File", "`"$targetScript`"",
        "-Mode", $ResumeMode
    )
    if ($ResumeExportWord) { $argList += "-ExportWord" }
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $argList += "-OutputPath"
        $argList += "`"$OutputPath`""
    }
    if ($OpenReport) { $argList += "-OpenReport" }

    $psExe = "powershell.exe"
    try {
        $currProc = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
        if (-not [string]::IsNullOrWhiteSpace($currProc) -and (Test-Path -LiteralPath $currProc)) {
            $psExe = $currProc
        }
    } catch {
    }

    try {
        Write-Host (U "  [*] \u0110ang m\u1EDF c\u1EEDa s\u1ED5 PowerShell v\u1EDBi quy\u1EC1n ADMINISTRATOR CAO NH\u1EA4T...") -ForegroundColor Green
        Start-Process -FilePath $psExe -ArgumentList ($argList -join " ") -Verb RunAs -ErrorAction Stop | Out-Null
        return $true
    } catch {
        Write-Host (U "  [!] Ng\u01B0\u1EDDi d\u00F9ng \u0111\u00E3 t\u1EEB ch\u1ED1i UAC ho\u1EB7c kh\u00F4ng th\u1EC3 n\u00E2ng quy\u1EC1n: $($_.Exception.Message)") -ForegroundColor Yellow
        return $false
    }
}

# ---------------------------------------------------------------------------
# 3. SAFE WMI/CIM, NUMERIC CONVERTERS & TEXT HELPERS (ZERO RED ERROR LEAKS)
# ---------------------------------------------------------------------------
function Get-SafeCim {
    param(
        [Parameter(Mandatory = $true)][string]$ClassName,
        [string]$Namespace = "root\cimv2",
        [string]$Filter = ""
    )
    if (-not $Script:IsWindowsOs) { return @() }
    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) {
            $params = @{
                ClassName   = $ClassName
                Namespace   = $Namespace
                ErrorAction = "SilentlyContinue"
            }
            if (-not [string]::IsNullOrWhiteSpace($Filter)) {
                $params["Filter"] = $Filter
            }
            $res = @(Get-CimInstance @params 2>$null)
            return $res
        }
        if (Get-Command Get-WmiObject -ErrorAction SilentlyContinue) {
            $wmiParams = @{
                Class       = $ClassName
                Namespace   = $Namespace
                ErrorAction = "SilentlyContinue"
            }
            if (-not [string]::IsNullOrWhiteSpace($Filter)) {
                $wmiParams["Filter"] = $Filter
            }
            $res2 = @(Get-WmiObject @wmiParams 2>$null)
            return $res2
        }
        return @()
    } catch {
        return @()
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

function Get-PropValue {
    param(
        [AllowNull()]$InputObject,
        [Parameter(Mandatory = $true)][string]$Name,
        $Default = $null
    )
    if ($null -eq $InputObject) { return $Default }
    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($Name) -and $null -ne $InputObject[$Name]) {
            return $InputObject[$Name]
        }
        return $Default
    }
    try {
        $p = $InputObject.PSObject.Properties[$Name]
        if ($null -ne $p -and $null -ne $p.Value) {
            return $p.Value
        }
    } catch {
    }
    return $Default
}

function To-Int64 {
    param([AllowNull()]$Val, [int64]$Default = 0)
    if ($null -eq $Val) { return $Default }
    try {
        if ($Val -is [int64])  { return $Val }
        if ($Val -is [int32])  { return [int64]$Val }
        if ($Val -is [uint32]) { return [int64]$Val }
        if ($Val -is [uint16]) { return [int64]$Val }
        if ($Val -is [int16])  { return [int64]$Val }
        if ($Val -is [byte])   { return [int64]$Val }
        if ($Val -is [uint64]) {
            if ($Val -gt [uint64][int64]::MaxValue) { return [int64]::MaxValue }
            return [int64]$Val
        }
        $s = ([string]$Val).Trim()
        if ([string]::IsNullOrEmpty($s)) { return $Default }
        $parsed = [int64]0
        if ([int64]::TryParse($s, [ref]$parsed)) {
            return $parsed
        }
        $d = [double]0
        if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$d)) {
            return [int64][Math]::Round($d)
        }
        return $Default
    } catch {
        return $Default
    }
}

function To-Double {
    param([AllowNull()]$Val, [double]$Default = 0.0)
    if ($null -eq $Val) { return $Default }
    try {
        if ($Val -is [double]) { return $Val }
        if ($Val -is [single]) { return [double]$Val }
        $s = ([string]$Val).Trim()
        if ([string]::IsNullOrEmpty($s)) { return $Default }
        $d = [double]0
        if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$d)) {
            return $d
        }
        return [double]$Val
    } catch {
        return $Default
    }
}

function Clean-HardwareString {
    param([AllowNull()][string]$Value, [string]$Fallback = "N/A")
    if ([string]::IsNullOrWhiteSpace($Value)) { return $Fallback }
    $clean = [regex]::Replace($Value, '[\x00-\x1F]+', ' ').Trim()
    $clean = [regex]::Replace($clean, '\s{2,}', ' ')
    if ([string]::IsNullOrWhiteSpace($clean)) { return $Fallback }
    $placeholders = @(
        "To be filled by O.E.M.",
        "System Product Name",
        "System Serial Number",
        "System Manufacturer",
        "Default string",
        "Not Specified",
        "None",
        "OEM",
        "O.E.M."
    )
    foreach ($ph in $placeholders) {
        if ($clean.Equals($ph, [System.StringComparison]::OrdinalIgnoreCase)) {
            return (U "Kh\u00F4ng khai b\u00E1o (OEM/Default)")
        }
    }
    return $clean
}

function Format-BytesBinary {
    param([double]$Bytes)
    if ($Bytes -le 0) { return "0 GB" }
    $tb = 1099511627776.0
    $gb = 1073741824.0
    $mb = 1048576.0
    if ($Bytes -ge $tb) {
        return ("{0:N2} TB ({1:N2} GB)" -f ($Bytes / $tb), ($Bytes / $gb))
    }
    if ($Bytes -ge $gb) {
        return ("{0:N2} GB" -f ($Bytes / $gb))
    }
    return ("{0:N0} MB" -f ($Bytes / $mb))
}

function Format-BytesDecimalAndBinary {
    param([double]$Bytes)
    if ($Bytes -le 0) { return "0 GB" }
    $decGb = $Bytes / 1000000000.0
    $binGb = $Bytes / 1073741824.0
    if ($decGb -ge 1000.0) {
        $decTb = $Bytes / 1000000000000.0
        return (U ("{0:N2} TB danh \u0111\u1ECBnh ({1:N0} GB) | M\u00E1y \u0111\u1ECDc th\u1EF1c t\u1EBF: {2:N2} GB" -f $decTb, $decGb, $binGb))
    }
    return (U ("{0:N0} GB danh \u0111\u1ECBnh | M\u00E1y \u0111\u1ECDc th\u1EF1c t\u1EBF: {1:N2} GB" -f $decGb, $binGb))
}

# ---------------------------------------------------------------------------
# 4. MODERN CONSOLE TUI RENDERER (100% CONSOLAS GLYPH SAFE)
# ---------------------------------------------------------------------------
function Get-ConsoleWidth {
    $w = 108
    try {
        if ($Host -and $Host.UI -and $Host.UI.RawUI -and $Host.UI.RawUI.WindowSize.Width -ge 80) {
            $w = [Math]::Min(124, [int]$Host.UI.RawUI.WindowSize.Width - 2)
        }
    } catch {
    }
    return $w
}

function Split-WrappedLines {
    param([AllowNull()][string]$Text, [int]$MaxWidth = 70)
    if ([string]::IsNullOrEmpty($Text)) { return @("") }
    if ($MaxWidth -lt 12) { $MaxWidth = 12 }
    $rawLines = $Text -replace "`r`n", "`n" -split "`n"
    $result = New-Object System.Collections.Generic.List[string]
    foreach ($line in $rawLines) {
        if ($line.Length -le $MaxWidth) {
            $result.Add($line)
            continue
        }
        $remaining = $line
        while ($remaining.Length -gt $MaxWidth) {
            $cut = $remaining.LastIndexOf(' ', $MaxWidth)
            if ($cut -le [int]($MaxWidth * 0.35)) {
                $cut = $MaxWidth
            }
            $result.Add($remaining.Substring(0, $cut).TrimEnd())
            $remaining = $remaining.Substring($cut).TrimStart()
        }
        if ($remaining.Length -gt 0) {
            $result.Add($remaining)
        }
    }
    return $result.ToArray()
}

function Show-AppBanner {
    $title1 = U "H\u1EC6 TH\u1ED0NG KI\u1EC2M TRA, NGHI\u1EC6M THU C\u1EA4U H\u00CCNH, B\u1EA2N QUY\u1EC0N & B\u1EA2O M\u1EACT M\u00C1Y T\u00CDNH TO\u00C0N DI\u1EC6N"
    $copy   = $Script:CopyrightText

    $isAdmin = Test-IsAdministrator
    $privBadge = U "[CH\u1EBE \u0110\u1ED8: USER TH\u01AF\u1EDCNG - Nh\u1EA5n ph\u00EDm A \u0111\u1EC3 n\u00E2ng quy\u1EC1n Admin t\u1ED1i \u0111a]"
    $privColor = "Yellow"
    if ($isAdmin) {
        $privBadge = U "[QUY\u1EC0N H\u1EA0N CAO NH\u1EA4T: ADMINISTRATOR + SeBackupPrivilege \u0110\u00C3 K\u00CDCH HO\u1EA0T]"
        $privColor = "Green"
    }

    $compName = [System.Environment]::MachineName
    $userName = [System.Environment]::UserName
    $nowStr   = (Get-Date).ToString("dd/MM/yyyy HH:mm:ss")
    $infoLine = U "M\u00E1y: $compName  |  T\u00E0i kho\u1EA3n: $userName  |  Th\u1EDDi gian: $nowStr"

    $w = Get-ConsoleWidth
    foreach ($ln in @($title1, $copy, $privBadge, $infoLine)) {
        if (($ln.Length + 4) -gt $w) {
            $w = $ln.Length + 4
        }
    }
    $inner     = $w - 4
    $borderTop = (U "\u2554") + ((U "\u2550") * ($w - 2)) + (U "\u2557")
    $borderMid = (U "\u2560") + ((U "\u2550") * ($w - 2)) + (U "\u2563")
    $borderBot = (U "\u255A") + ((U "\u2550") * ($w - 2)) + (U "\u255D")
    $vBar      = U "\u2551"

    Write-Host ""
    Write-Host $borderTop -ForegroundColor Cyan
    Write-Host ("{0} {1} {0}" -f $vBar, $title1.PadRight($inner)) -ForegroundColor White
    Write-Host $borderMid -ForegroundColor Cyan
    Write-Host ("{0} {1} {0}" -f $vBar, $copy.PadRight($inner)) -ForegroundColor Yellow
    Write-Host $borderMid -ForegroundColor Cyan
    Write-Host ("{0} {1} {0}" -f $vBar, $infoLine.PadRight($inner)) -ForegroundColor Gray
    Write-Host ("{0} {1} {0}" -f $vBar, $privBadge.PadRight($inner)) -ForegroundColor $privColor
    Write-Host $borderBot -ForegroundColor Cyan
}

function Write-SectionHeader {
    param([string]$Title, [string]$Subtitle = "")
    $w = Get-ConsoleWidth
    $line = (U "\u2550") * $w
    Write-Host ""
    Write-Host $line -ForegroundColor DarkCyan
    Write-Host ("  >> " + $Title) -ForegroundColor Cyan
    if (-not [string]::IsNullOrWhiteSpace($Subtitle)) {
        Write-Host ("     " + $Subtitle) -ForegroundColor DarkGray
    }
    Write-Host $line -ForegroundColor DarkCyan
}

function Write-KeyValueTable {
    param(
        [AllowEmptyCollection()][AllowNull()][array]$Rows = @(),
        [int]$KeyWidth = 34
    )
    if ($null -eq $Rows -or $Rows.Count -eq 0) { return }
    $w = Get-ConsoleWidth
    $valWidth = $w - $KeyWidth - 7
    if ($valWidth -lt 28) { $valWidth = 28 }

    $hChar = U "\u2500"
    $top   = (U "\u250C") + ($hChar * ($KeyWidth + 2)) + (U "\u252C") + ($hChar * ($valWidth + 2)) + (U "\u2510")
    $sep   = (U "\u251C") + ($hChar * ($KeyWidth + 2)) + (U "\u253C") + ($hChar * ($valWidth + 2)) + (U "\u2524")
    $bot   = (U "\u2514") + ($hChar * ($KeyWidth + 2)) + (U "\u2534") + ($hChar * ($valWidth + 2)) + (U "\u2518")
    $v     = U "\u2502"

    Write-Host $top -ForegroundColor DarkGray
    for ($idx = 0; $idx -lt $Rows.Count; $idx++) {
        $row = $Rows[$idx]
        $kText = [string](Get-PropValue $row "Key" "")
        $vText = [string](Get-PropValue $row "Value" "")
        $tone  = [string](Get-PropValue $row "Tone" "Default")

        $valColor = "White"
        switch ($tone) {
            "Good"    { $valColor = "Green" }
            "Warn"    { $valColor = "Yellow" }
            "Bad"     { $valColor = "Red" }
            "Accent"  { $valColor = "Cyan" }
            "Muted"   { $valColor = "Gray" }
        }

        $kLines = @(Split-WrappedLines -Text $kText -MaxWidth $KeyWidth)
        $vLines = @(Split-WrappedLines -Text $vText -MaxWidth $valWidth)
        $maxL   = [Math]::Max($kLines.Count, $vLines.Count)

        for ($l = 0; $l -lt $maxL; $l++) {
            $kl = ""
            if ($l -lt $kLines.Count) { $kl = $kLines[$l] }
            $vl = ""
            if ($l -lt $vLines.Count) { $vl = $vLines[$l] }

            Write-Host "$v " -NoNewline -ForegroundColor DarkGray
            Write-Host ($kl.PadRight($KeyWidth)) -NoNewline -ForegroundColor Gray
            Write-Host " $v " -NoNewline -ForegroundColor DarkGray
            Write-Host ($vl.PadRight($valWidth)) -NoNewline -ForegroundColor $valColor
            Write-Host " $v" -ForegroundColor DarkGray
        }
        if ($idx -lt ($Rows.Count - 1)) {
            Write-Host $sep -ForegroundColor DarkGray
        }
    }
    Write-Host $bot -ForegroundColor DarkGray
}

function New-KvRow {
    param([string]$Key, [string]$Value, [string]$Tone = "Default")
    return [ordered]@{
        Key   = $Key
        Value = $Value
        Tone  = $Tone
    }
}

# ---------------------------------------------------------------------------
# 5. HARDWARE LOOKUP DICTIONARIES (JEDEC RAM, USB/PCI VID, EDID, CHIPSET/CPU)
# ---------------------------------------------------------------------------
function Resolve-RamVendor {
    param([AllowNull()][string]$RawVendor, [AllowNull()][string]$PartNumber)
    $v = ""
    if (-not [string]::IsNullOrWhiteSpace($RawVendor)) {
        $v = $RawVendor.Trim()
    }
    $pn = ""
    if (-not [string]::IsNullOrWhiteSpace($PartNumber)) {
        $pn = $PartNumber.Trim().ToUpperInvariant()
    }

    $hexMap = @{
        "80AD" = "SK Hynix";   "00AD" = "SK Hynix";   "AD00" = "SK Hynix"
        "80CE" = "Samsung";    "00CE" = "Samsung";    "CE00" = "Samsung"
        "802C" = "Micron";     "002C" = "Micron";     "2C00" = "Micron"
        "859B" = "Crucial (Micron)"; "059B" = "Crucial (Micron)"
        "0198" = "Kingston";   "7F98" = "Kingston";   "9801" = "Kingston"
        "029E" = "Corsair";    "7F7F9E" = "Corsair"
        "04CD" = "G.Skill";    "CD04" = "G.Skill"
        "04CB" = "ADATA";      "CB04" = "ADATA"
        "04EF" = "TeamGroup";  "EF04" = "TeamGroup"
        "014F" = "Transcend";  "017A" = "Apacer"
        "830B" = "Nanya";      "030B" = "Nanya"
        "02FE" = "Elpida";     "FE02" = "Elpida"
        "0420" = "Patriot";    "8551" = "Qimonda"
        "04B3" = "Silicon Power"; "0BA9" = "Lexar"
        "075D" = "CXMT";       "C1A8" = "CXMT"
        "0194" = "Smart Modular"; "86F1" = "InnoDisk"
        "0B92" = "Kingbank";   "0A45" = "Netac"
    }

    $normHex = ($v -replace '^0x', '').ToUpperInvariant().Trim()
    if ($hexMap.ContainsKey($normHex)) {
        return $hexMap[$normHex]
    }
    if ($normHex.Length -ge 4) {
        $last4 = $normHex.Substring($normHex.Length - 4)
        if ($hexMap.ContainsKey($last4)) {
            return $hexMap[$last4]
        }
    }

    # PartNumber prefix inference when BIOS omits vendor or writes 0000/Unknown
    if (-not [string]::IsNullOrEmpty($pn)) {
        if ($pn -match '^(M471|M378|M393|M425|M321|K4A|K4B)') { return "Samsung" }
        if ($pn -match '^(HMA|HMCG|HMT|HYM|H5AN|H5CG)')       { return "SK Hynix" }
        if ($pn -match '^(CT\d|BLS|BL2|BLE|BLT|CP\d)')        { return "Crucial (Micron)" }
        if ($pn -match '^(MTA|MTC|MT4|MT16|MT8)')             { return "Micron" }
        if ($pn -match '^(KVR|KF4|KF5|KHX|HX3|HX4|ACR|HP\d)') { return "Kingston" }
        if ($pn -match '^(CMK|CMW|CMH|CMS|CMT|CMG|CML|CMZ)')  { return "Corsair" }
        if ($pn -match '^(F3-|F4-|F5-)')                      { return "G.Skill" }
        if ($pn -match '^(AX4U|AX5U|AD4U|AD5U|AD3U|AO\d)')    { return "ADATA / XPG" }
        if ($pn -match '^(TED4|TED5|TF\d|TLZ|CTC)')           { return "TeamGroup" }
        if ($pn -match '^(LD4|LD5|LJ\d)')                     { return "Lexar" }
        if ($pn -match '^(JM\d|TS\d)')                        { return "Transcend" }
        if ($pn -match '^(NT\d)')                             { return "Nanya" }
    }

    if ([string]::IsNullOrWhiteSpace($v) -or $normHex -match '^(0+|FFFF+|UNKNOWN|MANUFACTURER\d*)$') {
        return (U "Ch\u01B0a r\u00F5 h\u00E3ng (OEM/Onboard)")
    }
    return (Clean-HardwareString $v (U "Ch\u01B0a r\u00F5 h\u00E3ng"))
}

function Resolve-SmbiosRamType {
    param([int]$SmbiosType, [int]$MemoryType, [int]$Speed)
    switch ($SmbiosType) {
        20 { return "DDR" }
        21 { return "DDR2" }
        22 { return "DDR2 FB-DIMM" }
        24 { return "DDR3" }
        26 { return "DDR4" }
        27 { return "LPDDR" }
        28 { return "LPDDR2" }
        29 { return "LPDDR3" }
        30 { return "LPDDR4 / LPDDR4x" }
        34 { return "DDR5" }
        35 { return "LPDDR5 / LPDDR5x" }
    }
    switch ($MemoryType) {
        20 { return "DDR" }
        21 { return "DDR2" }
        24 { return "DDR3" }
        26 { return "DDR4" }
    }
    if ($Speed -ge 4400) { return "DDR5 / LPDDR5" }
    if ($Speed -ge 2133) { return "DDR4" }
    if ($Speed -ge 1066) { return "DDR3" }
    return "DRAM"
}

function Resolve-RamFormFactor {
    param([int]$FormFactor)
    switch ($FormFactor) {
        8  { return "DIMM (PC Desktop)" }
        12 { return "SODIMM (Laptop / Mini-PC)" }
        13 { return "SRIMM" }
        6  { return (U "H\u00E0n li\u1EC1n tr\u00EAn Main (Row of chips / BGA)") }
        default { return "DIMM/Module" }
    }
}

function Resolve-UsbOrPciVendor {
    param([AllowNull()][string]$DeviceId, [AllowNull()][string]$RawManufacturer, [AllowNull()][string]$DeviceName)
    $vidMap = @{
        "046D" = "Logitech";          "1532" = "Razer";             "1B1C" = "Corsair"
        "0951" = "Kingston / HyperX"; "1038" = "SteelSeries";       "24AE" = "Rapoo"
        "258A" = "SinoWealth (DareU / Royal Kludge / Gaming OEM)"
        "04D9" = "Holtek (Filco / Fuhlen / Mechanical OEM)"
        "09DA" = "A4Tech";            "0458" = "Genius (KYE)";      "0B05" = "ASUS"
        "413C" = "Dell";              "03F0" = "HP";                "17EF" = "Lenovo"
        "045E" = "Microsoft";         "05AC" = "Apple";             "054C" = "Sony"
        "0ECB" = "JBL / Harman";      "2D99" = "Edifier";           "1395" = "Sennheiser"
        "0BDA" = "Realtek";           "8086" = "Intel";             "8087" = "Intel"
        "10EC" = "Realtek";           "1022" = "AMD";               "10DE" = "NVIDIA"
        "0E8D" = "MediaTek";          "0CF3" = "Qualcomm Atheros";  "168C" = "Qualcomm Atheros"
        "14E4" = "Broadcom";          "2357" = "TP-Link";           "148F" = "Ralink / MediaTek"
        "04A9" = "Canon";             "04F9" = "Brother";           "04B8" = "Epson"
        "090C" = "Silicon Motion";    "0781" = "SanDisk";           "1058" = "Western Digital"
        "0BC2" = "Seagate";           "04E8" = "Samsung";           "18A5" = "Verbatim"
        "8564" = "Transcend";         "125F" = "ADATA";             "058F" = "Alcor Micro"
        "0C45" = "Sonix / Microdia";  "1BCF" = "Sunplus";           "04F2" = "Chicony"
        "04CA" = "Lite-On";           "06CB" = "Synaptics";         "04F3" = "ELAN"
        "27C6" = "Goodix";            "1EA7" = "2.4G Wireless Gaming OEM"
        "25A7" = "Areson (2.4G Gaming Mouse)"; "320F" = "Evision (Mechanical RGB Keyboard)"
        "3151" = "Yichip Wireless";   "1A2C" = "Semico USB Keyboard"
        "056A" = "Wacom";             "28DE" = "Valve";             "046A" = "Cherry"
        "2516" = "Cooler Master";     "1E7D" = "ROCCAT";            "3434" = "Keychron"
        "2DC8" = "8BitDo";            "0FD9" = "Elgato";            "093A" = "PixArt Imaging"
        "1D6B" = "USB Host";          "2109" = "VIA Labs";          "174C" = "ASMedia"
        "2BEF" = "Hikvision";         "2C7C" = "Quectel";           "12D1" = "Huawei"
        "2717" = "Xiaomi";            "18D1" = "Google";            "0BB4" = "HTC"
    }

    if (-not [string]::IsNullOrWhiteSpace($DeviceId)) {
        if ($DeviceId -match '(?:VID_|VEN_)([0-9A-Fa-f]{4})') {
            $vid = $Matches[1].ToUpperInvariant()
            if ($vidMap.ContainsKey($vid)) {
                return $vidMap[$vid]
            }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($DeviceName)) {
        $brandPatterns = @(
            "Logitech", "Razer", "Corsair", "HyperX", "Kingston", "SteelSeries",
            "Rapoo", "DareU", "Fuhlen", "Keychron", "Akko", "Royal Kludge",
            "A4Tech", "Genius", "ASUS", "Dell", "HP", "Lenovo", "Acer", "MSI",
            "Apple", "Microsoft", "Sony", "JBL", "Harman", "Edifier", "Bose",
            "Sennheiser", "Marshall", "Realtek", "NVIDIA", "AMD", "Intel",
            "TP-Link", "Canon", "Brother", "Epson", "Samsung", "LG", "Hikvision"
        )
        foreach ($bp in $brandPatterns) {
            if ($DeviceName -match "(?i)\b$([regex]::Escape($bp))\b") {
                return $bp
            }
        }
    }

    $rawClean = Clean-HardwareString $RawManufacturer ""
    if (-not [string]::IsNullOrWhiteSpace($rawClean)) {
        if ($rawClean -notmatch '(?i)(Standard system devices|Generic|Microsoft|Standard keyboards|Standard USB|HID-compliant|Compatible)') {
            return $rawClean
        }
        if ($rawClean -match '(?i)^Microsoft$' -and $DeviceName -match '(?i)Microsoft') {
            return "Microsoft"
        }
    }
    return (U "Thi\u1EBFt b\u1ECB chu\u1EA9n HID/OEM (Kh\u00F4ng ghi m\u00E3 h\u00E3ng ri\u00EAng)")
}

function Resolve-EdidManufacturer {
    param([AllowNull()][string]$Code)
    if ([string]::IsNullOrWhiteSpace($Code)) { return (U "Kh\u00F4ng r\u00F5 h\u00E3ng") }
    $c = $Code.Trim().ToUpperInvariant()
    $map = @{
        "DEL" = "Dell";        "SAM" = "Samsung";     "GSM" = "LG Electronics"
        "LGD" = "LG Display (Laptop Panel)";          "AOC" = "AOC"
        "AUS" = "ASUS";        "ACI" = "ASUS";        "ACR" = "Acer"
        "HWP" = "HP";          "HPN" = "HP";          "LEN" = "Lenovo"
        "BNQ" = "BenQ";        "MSI" = "MSI";         "VSC" = "ViewSonic"
        "PHL" = "Philips";     "SNY" = "Sony";        "APP" = "Apple"
        "GBT" = "GIGABYTE";    "HKC" = "HKC";         "XMJ" = "Xiaomi"
        "BOE" = "BOE Display (Laptop Panel)";         "AUO" = "AU Optronics (Laptop Panel)"
        "CMN" = "Innolux (Laptop Panel)";             "SHP" = "Sharp Display"
        "CSO" = "CSOT Display";                       "IVM" = "Iiyama"
        "EIZ" = "EIZO";        "NEC" = "NEC"
    }
    if ($map.ContainsKey($c)) { return "$($map[$c]) ($c)" }
    return $c
}

function Resolve-CpuMaxTurboGHz {
    param([AllowNull()][string]$CpuName, [int]$MaxClockMHz)
    $n = ""
    if (-not [string]::IsNullOrWhiteSpace($CpuName)) { $n = $CpuName }

    # Curated reference table for popular Intel & AMD CPUs where WMI MaxClockSpeed only reports Base Clock
    $turboTable = [ordered]@{
        "i9-14900K" = 6.0; "i9-14900" = 5.8; "i7-14700K" = 5.6; "i7-14700" = 5.4; "i5-14600K" = 5.3; "i5-14500" = 5.0; "i5-14400" = 4.7; "i3-14100" = 4.7
        "i9-13900K" = 5.8; "i9-13900H" = 5.4; "i7-13700K" = 5.4; "i7-13700" = 5.2; "i7-13620H" = 4.9; "i7-1355U" = 5.0; "i5-13600K" = 5.1; "i5-13500" = 4.8; "i5-13400" = 4.6; "i5-13420H" = 4.6; "i5-1335U" = 4.6; "i3-13100" = 4.5
        "i9-12900K" = 5.2; "i7-12700K" = 5.0; "i7-12700" = 4.9; "i7-12700H" = 4.7; "i5-12600K" = 4.9; "i5-12500" = 4.6; "i5-12400" = 4.4; "i5-12450H" = 4.4; "i5-1235U" = 4.4; "i3-12100" = 4.3
        "i9-11900K" = 5.3; "i7-11700K" = 5.0; "i7-11700" = 4.9; "i7-1165G7" = 4.7; "i5-11600K" = 4.9; "i5-11400" = 4.4; "i5-1135G7" = 4.2
        "i9-10900K" = 5.3; "i7-10700K" = 5.1; "i7-10700" = 4.8; "i5-10600K" = 4.8; "i5-10400" = 4.3; "i3-10105" = 4.4; "i3-10100" = 4.3
        "i9-9900K"  = 5.0; "i7-9700K"  = 4.9; "i7-9700"  = 4.7; "i5-9600K"  = 4.6; "i5-9400"  = 4.1; "i3-9100"  = 4.2
        "i7-8700K"  = 4.7; "i7-8700"   = 4.6; "i5-8500"  = 4.1; "i5-8400"   = 4.0; "i5-8250U" = 3.4; "i7-8550U" = 4.0
        "i7-7700K"  = 4.5; "i7-7700"   = 4.2; "i5-7500"  = 3.8; "i5-7400"   = 3.5; "i7-6700"  = 4.0; "i5-6500"  = 3.6
        "Ryzen 9 9950X" = 5.7; "Ryzen 9 9900X" = 5.6; "Ryzen 7 9700X" = 5.5; "Ryzen 5 9600X" = 5.4
        "Ryzen 9 7950X" = 5.7; "Ryzen 9 7900X" = 5.6; "Ryzen 7 7800X3D" = 5.0; "Ryzen 7 7700X" = 5.4; "Ryzen 5 7600X" = 5.3; "Ryzen 5 7600" = 5.1
        "Ryzen 9 5950X" = 4.9; "Ryzen 9 5900X" = 4.8; "Ryzen 7 5800X" = 4.7; "Ryzen 7 5700X" = 4.6; "Ryzen 7 5700G" = 4.6; "Ryzen 5 5600X" = 4.6; "Ryzen 5 5600G" = 4.4; "Ryzen 5 5600" = 4.4; "Ryzen 5 5500" = 4.2
        "Ryzen 7 3700X" = 4.4; "Ryzen 5 3600X" = 4.4; "Ryzen 5 3600" = 4.2; "Ryzen 3 3200G" = 4.0
    }

    foreach ($key in $turboTable.Keys) {
        if ($n -match "(?i)\b$([regex]::Escape($key))") {
            return [double]$turboTable[$key]
        }
    }
    if ($MaxClockMHz -gt 0) {
        return [Math]::Round($MaxClockMHz / 1000.0, 2)
    }
    return 0.0
}

function Resolve-PlatformCompatibility {
    param(
        [AllowNull()][string]$BoardProduct,
        [AllowNull()][string]$BoardVendor,
        [AllowNull()][string]$CpuName,
        [AllowNull()][string]$CpuSocketRaw,
        [bool]$IsLaptop = $false,
        [int]$RamSlots = 2,
        [string]$DetectedRamType = "DDR4",
        [double]$BiosMaxRamGB = 0
    )

    $bp   = ""
    if (-not [string]::IsNullOrWhiteSpace($BoardProduct)) { $bp = $BoardProduct.ToUpperInvariant() }
    $cpu  = ""
    if (-not [string]::IsNullOrWhiteSpace($CpuName)) { $cpu = $CpuName }
    $sock = ""
    if (-not [string]::IsNullOrWhiteSpace($CpuSocketRaw)) { $sock = $CpuSocketRaw }

    $chipset     = U "Chipset OEM / T\u00EDch h\u1EE3p"
    $socketStd   = Clean-HardwareString $sock "OEM Socket"
    $cpuSupport  = U "Theo danh s\u00E1ch QVL c\u1EE7a h\u00E3ng s\u1EA3n xu\u1EA5t Mainboard"
    $minRam      = U "T\u1ED1i thi\u1EC3u 4 GB (1 thanh); Khuy\u1EBFn ngh\u1ECB >= 8-16 GB cho Windows 10/11"
    $maxPerSlot  = 32
    $ramTypeNote = $DetectedRamType

    # Detect Chipset from Board Model string first
    $chipsetRegex = '\b(Z890|B860|H810|Z790|H770|B760|Z690|H670|B660|H610|W680|Z590|H570|B560|H510|Z490|H470|B460|H410|Z390|Z370|H370|B365|B360|H310|Z270|H270|B250|Z170|H170|B150|H110|Z97|H97|B85|H81|X299|X99|X79|X870E|X870|B850|B840|X670E|X670|B650E|B650|A620|X570|B550|A520|X470|B450|X370|B350|A320)\b'
    if ($bp -match $chipsetRegex) {
        $chipset = $Matches[1].ToUpperInvariant()
    }

    $isBgaLaptop = $IsLaptop
    if ($cpu -match '(?i)(-\d{4,5}(?:U|P|H|HX|HS|HK|G[147]|Y)|Core\s+Ultra\s+\d+\s+\d{3}[UHSV])' -or $sock -match '(?i)(BGA|FP\d|FT\d|FCBGA)') {
        if ($bp -notmatch $chipsetRegex) {
            $isBgaLaptop = $true
        }
    }

    if ($isBgaLaptop) {
        $socketStd  = U "BGA (CPU h\u00E0n tr\u1EF1c ti\u1EBFp tr\u00EAn Mainboard Laptop / Mini-PC)"
        if ($chipset -eq (U "Chipset OEM / T\u00EDch h\u1EE3p")) {
            $chipset = U "SoC / Chipset t\u00EDch h\u1EE3p tr\u00EAn Mainboard OEM ($BoardVendor)"
        }
        $cpuSupport = U "CPU h\u00E0n c\u1ED1 \u0111\u1ECBnh tr\u00EAn bo m\u1EA1ch ch\u1EE7 (BGA) \u2014 Kh\u00F4ng h\u1ED7 tr\u1EE3 th\u00E1o r\u1EDDi n\u00E2ng c\u1EA5p CPU nh\u01B0 m\u00E1y b\u00E0n (ch\u1EC9 n\u00E2ng c\u1EA5p \u0111\u01B0\u1EE3c RAM/SSD n\u1EBFu c\u00F2n khe r\u1EDDi)."
    }
    elseif ($chipset -match '^(Z890|B860|H810)$' -or $cpu -match '(?i)Core.*Ultra.*\s2\d{2}[KFST]?\b') {
        $socketStd   = "Intel Socket LGA1851"
        $cpuSupport  = U "H\u1ED7 tr\u1EE3 Intel Core Ultra Series 2 (Arrow Lake-S: Core Ultra 5 / Ultra 7 / Ultra 9 d\u00F2ng 200S)."
        $ramTypeNote = "DDR5"
        $maxPerSlot  = 64
    }
    elseif ($chipset -match '^(Z790|H770|B760|Z690|H670|B660|H610|W680)$' -or $cpu -match '(?i)i[3579]-1[234]\d{3}') {
        $socketStd  = "Intel Socket LGA1700"
        $cpuSupport = U "H\u1ED7 tr\u1EE3 Intel Core i3 / i5 / i7 / i9 Th\u1EBF h\u1EC7 12 (Alder Lake), Th\u1EBF h\u1EC7 13 (Raptor Lake) v\u00E0 Th\u1EBF h\u1EC7 14 (Raptor Lake Refresh), Pentium Gold G7400, Celeron G6900 (Th\u1EBF h\u1EC7 13/14 tr\u00EAn Main 600-series c\u1EA7n BIOS t\u01B0\u01A1ng th\u00EDch)."
        if ($DetectedRamType -match 'DDR5') { $maxPerSlot = 48 } else { $maxPerSlot = 32 }
    }
    elseif ($chipset -match '^(Z590|H570|B560|H510)$') {
        $socketStd  = "Intel Socket LGA1200"
        $cpuSupport = U "H\u1ED7 tr\u1EE3 Intel Core i3 / i5 / i7 / i9 Th\u1EBF h\u1EC7 10 (Comet Lake) v\u00E0 Th\u1EBF h\u1EC7 11 (Rocket Lake), Pentium Gold G6xxx, Celeron G59xx."
        $maxPerSlot = 32
    }
    elseif ($chipset -match '^(H410|B460)$') {
        $socketStd  = "Intel Socket LGA1200"
        $cpuSupport = U "H\u1ED7 tr\u1EE3 Intel Core i3 / i5 / i7 / i9 Th\u1EBF h\u1EC7 10 (Comet Lake), Pentium G6xxx, Celeron G59xx (L\u01B0u \u00FD: H410/B460 KH\u00D4NG h\u1ED7 tr\u1EE3 Th\u1EBF h\u1EC7 11)."
        $maxPerSlot = 32
    }
    elseif ($chipset -match '^(Z490|H470)$' -or $cpu -match '(?i)i[3579]-1[01]\d{3}') {
        $socketStd  = "Intel Socket LGA1200"
        $cpuSupport = U "H\u1ED7 tr\u1EE3 Intel Core i3 / i5 / i7 / i9 Th\u1EBF h\u1EC7 10 (Comet Lake) v\u00E0 Th\u1EBF h\u1EC7 11 (t\u00F9y c\u1EADp nh\u1EADt BIOS Mainboard)."
        $maxPerSlot = 32
    }
    elseif ($chipset -match '^(Z390|Z370|H370|B365|B360|H310)$' -or $cpu -match '(?i)i[3579]-[89]\d{3}') {
        $socketStd  = "Intel Socket LGA1151-v2 (300-Series)"
        $cpuSupport = U "H\u1ED7 tr\u1EE3 Intel Core i3 / i5 / i7 / i9 Th\u1EBF h\u1EC7 8 (Coffee Lake) v\u00E0 Th\u1EBF h\u1EC7 9 (Coffee Lake Refresh), Pentium Gold G5xxx, Celeron G49xx (Kh\u00F4ng l\u1EAFp chung v\u1EDBi Gen 6/7)."
        $maxPerSlot = 16
        if ($chipset -match '^(Z390|B365|H370)$') { $maxPerSlot = 32 }
    }
    elseif ($chipset -match '^(Z270|H270|B250|Z170|H170|B150|H110)$' -or $cpu -match '(?i)i[357]-[67]\d{3}') {
        $socketStd  = "Intel Socket LGA1151-v1 (100/200-Series)"
        $cpuSupport = U "H\u1ED7 tr\u1EE3 Intel Core i3 / i5 / i7 Th\u1EBF h\u1EC7 6 (Skylake) v\u00E0 Th\u1EBF h\u1EC7 7 (Kaby Lake), Pentium G44xx-G46xx, Celeron G39xx."
        $maxPerSlot = 16
    }
    elseif ($chipset -match '^(Z97|H97|B85|H81)$' -or $cpu -match '(?i)i[357]-4\d{3}') {
        $socketStd   = "Intel Socket LGA1150"
        $cpuSupport  = U "H\u1ED7 tr\u1EE3 Intel Core i3 / i5 / i7 Th\u1EBF h\u1EC7 4 (Haswell / Haswell Refresh), Xeon E3-12xx v3, Pentium G32xx-G34xx."
        $ramTypeNote = "DDR3"
        $maxPerSlot  = 8
    }
    elseif ($chipset -match '^(X870E|X870|B850|B840|X670E|X670|B650E|B650|A620)$' -or $cpu -match '(?i)Ryzen\s+[3579]\s+[789]\d{3}') {
        $socketStd   = "AMD Socket AM5 (LGA1718)"
        $cpuSupport  = U "H\u1ED7 tr\u1EE3 AMD Ryzen Th\u1EBF h\u1EC7 7000 Series (Zen 4), 8000G Series v\u00E0 9000 Series (Zen 5) (c\u1EADp nh\u1EADt AGESA BIOS t\u01B0\u01A1ng \u1EE9ng)."
        $ramTypeNote = "DDR5"
        $maxPerSlot  = 48
    }
    elseif ($chipset -match '^(X570|B550|A520|X470|B450|X370|B350|A320)$' -or $cpu -match '(?i)Ryzen\s+[3579]\s+[12345]\d{3}') {
        $socketStd  = "AMD Socket AM4 (PGA1331)"
        if ($chipset -match '^(B550|A520)$') {
            $cpuSupport = U "H\u1ED7 tr\u1EE3 AMD Ryzen 3000 Series, 4000G Series v\u00E0 5000 Series (Zen 2 / Zen 3)."
        } else {
            $cpuSupport = U "H\u1ED7 tr\u1EE3 AMD Ryzen Th\u1EBF h\u1EC7 1000 / 2000 / 3000 / 4000G / 5000 Series (t\u00F9y phi\u00EAn b\u1EA3n BIOS AGESA c\u1EE7a Mainboard)."
        }
        $maxPerSlot = 32
    }

    if ($ramTypeNote -match 'DDR5') {
        $minRam = U "T\u1ED1i thi\u1EC3u 8 GB (1 thanh 8GB DDR5); Khuy\u1EBFn ngh\u1ECB 16 GB - 32 GB (2 thanh ch\u1EA1y Dual Channel)"
        if ($maxPerSlot -lt 48) { $maxPerSlot = 48 }
    } elseif ($ramTypeNote -match 'DDR3') {
        $minRam = U "T\u1ED1i thi\u1EC3u 2 GB - 4 GB (1 thanh DDR3); Khuy\u1EBFn ngh\u1ECB >= 8 GB cho Windows 10"
        if ($maxPerSlot -gt 16) { $maxPerSlot = 8 }
    } elseif ($ramTypeNote -match 'LPDDR') {
        $minRam = U "RAM LPDDR h\u00E0n tr\u1EF1c ti\u1EBFp tr\u00EAn bo m\u1EA1ch (dung l\u01B0\u1EE3ng c\u1ED1 \u0111\u1ECBnh theo phi\u00EAn b\u1EA3n xu\u1EA5t x\u01B0\u1EDFng)"
    }

    $effSlots = $RamSlots
    if ($effSlots -le 0) { $effSlots = 2 }
    $specMaxGB = $effSlots * $maxPerSlot
    if ($BiosMaxRamGB -gt 0 -and $BiosMaxRamGB -lt $specMaxGB -and (-not ($ramTypeNote -match 'LPDDR'))) {
        $maxRamSummary = U ("BIOS/SMBIOS khai b\u00E1o: {0:N0} GB | Theo chu\u1EA9n Chipset ({1} khe x {2} GB): t\u1ED1i \u0111a {3:N0} GB" -f $BiosMaxRamGB, $effSlots, $maxPerSlot, $specMaxGB)
    } elseif ($BiosMaxRamGB -gt 0) {
        $maxRamSummary = U ("T\u1ED1i \u0111a {0:N0} GB ({1} khe v\u1EADt l\u00FD tr\u00EAn Mainboard)" -f $BiosMaxRamGB, $effSlots)
    } else {
        $maxRamSummary = U ("\u01AF\u1EDBc t\u00EDnh theo chu\u1EA9n Chipset: t\u1ED1i \u0111a {0:N0} GB ({1} khe x {2} GB)" -f $specMaxGB, $effSlots, $maxPerSlot)
    }

    $brands = U "T\u01B0\u01A1ng th\u00EDch m\u1ECDi h\u00E3ng RAM \u0111\u1EA1t chu\u1EA9n JEDEC \u0111\u00FAng th\u1EBF h\u1EC7 ($ramTypeNote): Samsung, SK Hynix, Kingston (Fury), Crucial / Micron, Corsair, G.Skill, ADATA / XPG, TeamGroup, Lexar, Kingmax..."
    if ($ramTypeNote -match 'LPDDR') {
        $brands = U "Chip nh\u1EDB LPDDR h\u00E0n li\u1EC1n tr\u00EAn Mainboard (Samsung / SK Hynix / Micron) \u2014 Ki\u1EC3m tra k\u1EF9 xem m\u00E1y c\u00F3 khe SODIMM m\u1EDF r\u1ED9ng kh\u00F4ng tr\u01B0\u1EDBc khi mua RAM."
    }

    return [ordered]@{
        Chipset              = $chipset
        StandardSocket       = $socketStd
        SupportedCpus        = $cpuSupport
        RamTypeSupported     = $ramTypeNote
        MinRamSupported      = $minRam
        MaxRamSupported      = $maxRamSummary
        CompatibleRamVendors = $brands
        IsBgaPlatform        = $isBgaLaptop
    }
}

function Convert-RegistryVramBytes {
    param([AllowNull()]$RawValue)
    if ($null -eq $RawValue) { return [int64]0 }
    try {
        if ($RawValue -is [byte[]]) {
            if ($RawValue.Length -ge 8) {
                return [BitConverter]::ToInt64($RawValue, 0)
            }
            if ($RawValue.Length -ge 4) {
                return [int64][BitConverter]::ToUInt32($RawValue, 0)
            }
            return [int64]0
        }
        $val = [int64]$RawValue
        if ($val -lt 0 -and $val -ge -2147483648) {
            $val = $val + [int64]4294967296
        }
        return $val
    } catch {
        return [int64]0
    }
}

# ---------------------------------------------------------------------------
# 6. LIVE HARDWARE & PERIPHERAL COLLECTORS (WITH MOCK SUPPORT FOR -SELFTEST)
# ---------------------------------------------------------------------------
function Collect-SystemAndOsInfo {
    param([AllowNull()][System.Collections.IDictionary]$Mock = $null)
    if ($null -ne $Mock -and $Mock.Contains("System")) { return $Mock["System"] }

    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        $cs   = @(Get-SafeCim -ClassName "Win32_ComputerSystem") | Select-Object -First 1
        $csp  = @(Get-SafeCim -ClassName "Win32_ComputerSystemProduct") | Select-Object -First 1
        $bios = @(Get-SafeCim -ClassName "Win32_BIOS") | Select-Object -First 1
        $enc  = @(Get-SafeCim -ClassName "Win32_SystemEnclosure") | Select-Object -First 1
        $os   = @(Get-SafeCim -ClassName "Win32_OperatingSystem") | Select-Object -First 1

        $compName = [System.Environment]::MachineName
        $mfg      = Clean-HardwareString ([string](Get-PropValue $cs "Manufacturer" ""))
        $model    = Clean-HardwareString ([string](Get-PropValue $cs "Model" ""))
        $family   = Clean-HardwareString ([string](Get-PropValue $cs "SystemFamily" "")) ""
        if ([string]::IsNullOrWhiteSpace($family)) {
            $family = Clean-HardwareString ([string](Get-PropValue $csp "Version" "")) (U "Kh\u00F4ng khai b\u00E1o")
        }
        $sku      = Clean-HardwareString ([string](Get-PropValue $cs "SystemSKUNumber" "")) (U "Kh\u00F4ng c\u00F3 m\u00E3 SKU ri\u00EAng (Custom/OEM)")
        $serial   = Clean-HardwareString ([string](Get-PropValue $bios "SerialNumber" ""))
        $uuid     = Clean-HardwareString ([string](Get-PropValue $csp "UUID" ""))

        # Chassis & Laptop / VM detection
        $chassisCodes = @()
        $rawChassis = Get-PropValue $enc "ChassisTypes" $null
        if ($null -ne $rawChassis) { $chassisCodes = @($rawChassis) }
        $isLaptop = $false
        $chassisLabel = "Desktop / PC"
        foreach ($cc in $chassisCodes) {
            $ccNum = To-Int64 $cc 0
            if (@(8, 9, 10, 11, 14, 30, 31, 32) -contains $ccNum) {
                $isLaptop = $true
                $chassisLabel = "Laptop / Notebook"
                break
            }
            if ($ccNum -eq 13) { $chassisLabel = "All-in-One PC" }
            if (@(17, 23) -contains $ccNum) { $chassisLabel = "Server / Workstation Chassis" }
        }

        $vmSign = "$mfg $model $([string](Get-PropValue $bios 'Version' ''))"
        $isVm = $false
        $vmType = U "M\u00E1y t\u00EDnh v\u1EADt l\u00FD th\u1EADt (Physical Hardware)"
        if ($vmSign -match '(?i)(VMware|VirtualBox|VBOX|KVM|QEMU|Virtual Machine|Xen|Parallels|Bochs)') {
            $isVm = $true
            $vmType = U "M\u00C1Y \u1EA2O (Virtual Machine: $mfg $model) \u2014 C\u1EA2NH B\u00C1O KHI NGHI\u1EC6M THU PH\u1EA6N C\u1EE8NG!"
        }

        # BIOS, UEFI, SecureBoot, TPM
        $biosVendor = Clean-HardwareString ([string](Get-PropValue $bios "Manufacturer" ""))
        $biosVer    = Clean-HardwareString ([string](Get-PropValue $bios "SMBIOSBIOSVersion" ""))
        $biosDateStr = "N/A"
        $rawBiosDate = Get-PropValue $bios "ReleaseDate" $null
        if ($rawBiosDate -is [DateTime]) {
            $biosDateStr = $rawBiosDate.ToString("dd/MM/yyyy")
        }

        $bootMode = "Legacy BIOS / Unknown"
        if ($Script:IsWindowsOs) {
            try {
                if (Test-Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecureBoot\State" -ErrorAction SilentlyContinue) {
                    $bootMode = "UEFI"
                } elseif ($env:firmware_type -eq "UEFI") {
                    $bootMode = "UEFI"
                }
            } catch { }
        }

        $secBoot = U "Kh\u00F4ng h\u1ED7 tr\u1EE3 ho\u1EB7c \u0111ang T\u1EAFt"
        if ($Script:IsWindowsOs) {
            try {
                $sbProps = Get-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecureBoot\State" -Name "UEFISecureBootEnabled" -ErrorAction SilentlyContinue
                if ($null -ne $sbProps) {
                    $sbVal = To-Int64 (Get-PropValue $sbProps "UEFISecureBootEnabled" -1) -1
                    if ($sbVal -eq 1) {
                        $secBoot = U "\u0110ang B\u1EACT (Enabled)"
                        $bootMode = "UEFI"
                    } elseif ($sbVal -eq 0) {
                        $secBoot = U "\u0110ang T\u1EAET (Disabled)"
                        $bootMode = "UEFI"
                    }
                }
            } catch { }
        }

        $tpmText = U "Kh\u00F4ng ph\u00E1t hi\u1EC7n TPM ho\u1EB7c c\u1EA7n quy\u1EC1n Admin"
        $tpmCim  = @(Get-SafeCim -ClassName "Win32_Tpm" -Namespace "root\cimv2\Security\MicrosoftTpm") | Select-Object -First 1
        if ($null -ne $tpmCim) {
            $specVer = Clean-HardwareString ([string](Get-PropValue $tpmCim "SpecVersion" ""))
            $isAct   = [bool](Get-PropValue $tpmCim "IsActivated_InitialValue" $false)
            $tpmState = U "Ch\u01B0a k\u00EDch ho\u1EA1t"
            if ($isAct) { $tpmState = U "\u0110ang ho\u1EA1t \u0111\u1ED9ng" }
            $tpmText = "TPM $specVer ($tpmState)"
        }

        # OS Details
        $osCaption = Clean-HardwareString ([string](Get-PropValue $os "Caption" ([System.Environment]::OSVersion.VersionString)))
        $osArch    = Clean-HardwareString ([string](Get-PropValue $os "OSArchitecture" "64-bit"))
        $osBuild   = Clean-HardwareString ([string](Get-PropValue $os "BuildNumber" ""))
        $dispVer   = ""
        if ($Script:IsWindowsOs) {
            try {
                $cv = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion" -ErrorAction SilentlyContinue
                if ($null -ne $cv) {
                    $dispVer = [string](Get-PropValue $cv "DisplayVersion" "")
                }
            } catch { }
        }
        $osFull = "$osCaption ($osArch)"
        if (-not [string]::IsNullOrWhiteSpace($dispVer)) { $osFull += " - Version $dispVer" }
        if (-not [string]::IsNullOrWhiteSpace($osBuild)) { $osFull += " (Build $osBuild)" }

        $installStr = "N/A"
        $rawInstall = Get-PropValue $os "InstallDate" $null
        if ($rawInstall -is [DateTime]) { $installStr = $rawInstall.ToString("dd/MM/yyyy HH:mm") }

        $uptimeStr = "N/A"
        $rawBoot = Get-PropValue $os "LastBootUpTime" $null
        if ($rawBoot -is [DateTime]) {
            $span = (Get-Date) - $rawBoot
            $uptimeStr = U ("{0} ng\u00E0y {1} gi\u1EDD {2} ph\u00FAt" -f [int]$span.TotalDays, $span.Hours, $span.Minutes)
        }

        # Battery Health (if Laptop)
        $batterySummary = U "Kh\u00F4ng c\u00F3 Pin (M\u00E1y b\u00E0n / Desktop)"
        $batList = @(Get-SafeCim -ClassName "Win32_Battery")
        if ($batList.Count -gt 0) {
            $isLaptop = $true
            $b0 = $batList[0]
            $pct = To-Int64 (Get-PropValue $b0 "EstimatedChargeRemaining" 0) 0
            $designCap = [int64]0
            $fullCap   = [int64]0
            $bStatic = @(Get-SafeCim -ClassName "BatteryStaticData" -Namespace "root\wmi") | Select-Object -First 1
            $bFull   = @(Get-SafeCim -ClassName "BatteryFullChargedCapacity" -Namespace "root\wmi") | Select-Object -First 1
            if ($null -ne $bStatic) { $designCap = To-Int64 (Get-PropValue $bStatic "DesignedCapacity" 0) 0 }
            if ($null -ne $bFull)   { $fullCap   = To-Int64 (Get-PropValue $bFull "FullChargedCapacity" 0) 0 }
            if ($designCap -gt 0 -and $fullCap -gt 0) {
                $wear = 0.0
                if ($fullCap -lt $designCap) {
                    $wear = [Math]::Round((1.0 - ([double]$fullCap / [double]$designCap)) * 100.0, 1)
                }
                $batterySummary = U ("Pin hi\u1EC7n t\u1EA1i: {0}% | Thi\u1EBFt k\u1EBF: {1:N0} mWh | S\u1EA1c \u0111\u1EA7y th\u1EF1c t\u1EBF: {2:N0} mWh | \u0110\u1ED9 chai pin: {3}%" -f $pct, $designCap, $fullCap, $wear)
            } else {
                $batterySummary = U ("C\u00F3 Pin Laptop (M\u1EE9c pin hi\u1EC7n t\u1EA1i: {0}%)" -f $pct)
            }
        }

        return [ordered]@{
            ComputerName    = $compName
            Manufacturer    = $mfg
            Model           = $model
            SystemFamily    = $family
            SystemSKU       = $sku
            SerialNumber    = $serial
            UUID            = $uuid
            ChassisType     = $chassisLabel
            IsLaptop        = $isLaptop
            IsVirtual       = $isVm
            MachineNature   = $vmType
            BiosInfo        = "$biosVendor - Ver: $biosVer ($biosDateStr)"
            BootAndSecurity = "Boot: $bootMode | Secure Boot: $secBoot | $tpmText"
            OsFullName      = $osFull
            OsInstallDate   = $installStr
            Uptime          = $uptimeStr
            BatteryInfo     = $batterySummary
        }
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

function Collect-CpuInfo {
    param([AllowNull()][System.Collections.IDictionary]$Mock = $null)
    if ($null -ne $Mock -and $Mock.Contains("Cpu")) { return $Mock["Cpu"] }

    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        $procs = @(Get-SafeCim -ClassName "Win32_Processor")
        if ($procs.Count -eq 0) {
            return [ordered]@{
                Name             = "Unknown CPU"
                Vendor           = "N/A"
                CoresThreads     = "N/A"
                SocketRaw        = "N/A"
                BaseClockText    = "N/A"
                CurrentClockText = "N/A"
                MaxClockText     = "N/A"
                CacheText        = "N/A"
                Virtualization   = "N/A"
            }
        }

        $p = $procs[0]
        $name   = Clean-HardwareString ([string](Get-PropValue $p "Name" ""))
        $vendor = Clean-HardwareString ([string](Get-PropValue $p "Manufacturer" ""))
        if ($vendor -eq "GenuineIntel") { $vendor = "Intel Corporation (GenuineIntel)" }
        if ($vendor -eq "AuthenticAMD") { $vendor = "Advanced Micro Devices - AMD (AuthenticAMD)" }

        $cores   = To-Int64 (Get-PropValue $p "NumberOfCores" 0) 0
        $threads = To-Int64 (Get-PropValue $p "NumberOfLogicalProcessors" 0) 0
        $sock    = Clean-HardwareString ([string](Get-PropValue $p "SocketDesignation" ""))
        $maxMHz  = [int][Math]::Min([int64]100000, [Math]::Max([int64]0, (To-Int64 (Get-PropValue $p "MaxClockSpeed" 0) 0)))
        $curMHz  = [int][Math]::Min([int64]100000, [Math]::Max([int64]0, (To-Int64 (Get-PropValue $p "CurrentClockSpeed" 0) 0)))
        $l2KB    = To-Int64 (Get-PropValue $p "L2CacheSize" 0) 0
        $l3KB    = To-Int64 (Get-PropValue $p "L3CacheSize" 0) 0
        $virt    = [bool](Get-PropValue $p "VirtualizationFirmwareEnabled" $false)

        # Base clock from brand string "@ X.XXGHz" if available, otherwise SMBIOS MaxClockSpeed
        $baseMHz = $maxMHz
        if ($name -match '@\s*(\d+(?:\.\d+)?)\s*GHz') {
            $baseMHz = [int]([Math]::Round((To-Double $Matches[1] 0.0) * 1000.0))
        }

        # Real-time clock via Processor Performance counter if on Windows
        $liveMHz = $curMHz
        if ($Script:IsWindowsOs -and $baseMHz -gt 0) {
            try {
                $perfList = @(Get-SafeCim -ClassName "Win32_PerfFormattedData_Counters_ProcessorInformation")
                foreach ($pf in $perfList) {
                    if ([string](Get-PropValue $pf "Name" "") -eq "_Total") {
                        $pctPerf = To-Double (Get-PropValue $pf "PercentProcessorPerformance" 0) 0.0
                        if ($pctPerf -gt 10.0 -and $pctPerf -lt 400.0) {
                            $liveMHz = [int]([Math]::Round($baseMHz * ($pctPerf / 100.0)))
                        }
                        break
                    }
                }
            } catch { }
        }

        $turboGHz = Resolve-CpuMaxTurboGHz -CpuName $name -MaxClockMHz $maxMHz
        $baseText = U ("{0:N2} GHz ({1} MHz)" -f ($baseMHz / 1000.0), $baseMHz)
        $currText = U ("{0:N2} GHz ({1} MHz)" -f ($liveMHz / 1000.0), $liveMHz)

        $smbiosMaxGHz = [Math]::Round($maxMHz / 1000.0, 2)
        if ($turboGHz -gt ($smbiosMaxGHz + 0.15)) {
            $maxText = U ("Turbo Boost t\u1ED1i \u0111a l\u00EAn t\u1EDBi ~{0:N2} GHz ({1:N0} MHz) | Xung chu\u1EA9n SMBIOS \u0111\u1ECDc: {2:N2} GHz ({3} MHz)" -f $turboGHz, ($turboGHz * 1000), $smbiosMaxGHz, $maxMHz)
        } else {
            $maxText = U ("{0:N2} GHz ({1} MHz)" -f $smbiosMaxGHz, $maxMHz)
        }

        $l2MB = [Math]::Round([double]$l2KB / 1024.0, 2)
        $l3MB = [Math]::Round([double]$l3KB / 1024.0, 2)
        $virtText = U "\u0110ang T\u1EAFt ho\u1EB7c ch\u01B0a b\u1EADt trong BIOS"
        if ($virt) { $virtText = U "\u0110ang B\u1EACT (Enabled)" }

        $cpuCountNote = ""
        if ($procs.Count -gt 1) { $cpuCountNote = " ($($procs.Count) CPU Sockets)" }

        return [ordered]@{
            Name             = "$name$cpuCountNote"
            Vendor           = $vendor
            CoresThreads     = U ("$cores Nh\u00E2n v\u1EADt l\u00FD (Cores) / $threads Lu\u1ED3ng x\u1EED l\u00FD (Threads)")
            SocketRaw        = $sock
            BaseClockText    = $baseText
            CurrentClockText = $currText
            MaxClockText     = $maxText
            CacheText        = "L2 Cache: $l2MB MB  |  L3 Cache: $l3MB MB"
            Virtualization   = $virtText
        }
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

function Collect-RamAndBoardInfo {
    param(
        [AllowNull()][System.Collections.IDictionary]$SystemInfo = $null,
        [AllowNull()][System.Collections.IDictionary]$CpuInfo = $null,
        [AllowNull()][System.Collections.IDictionary]$Mock = $null
    )
    if ($null -ne $Mock -and $Mock.Contains("Ram") -and $Mock.Contains("Board")) {
        return @{ Ram = $Mock["Ram"]; Board = $Mock["Board"] }
    }

    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        $bb   = @(Get-SafeCim -ClassName "Win32_BaseBoard") | Select-Object -First 1
        $arrs = @(Get-SafeCim -ClassName "Win32_PhysicalMemoryArray")
        $mems = @(Get-SafeCim -ClassName "Win32_PhysicalMemory")
        $os   = @(Get-SafeCim -ClassName "Win32_OperatingSystem") | Select-Object -First 1

        $totalSlots = 0
        $maxCapKB   = [int64]0
        foreach ($a in $arrs) {
            $use = To-Int64 (Get-PropValue $a "Use" 3) 3
            if ($use -eq 3 -or $arrs.Count -eq 1) {
                $totalSlots += [int][Math]::Min([int64]64, [Math]::Max([int64]0, (To-Int64 (Get-PropValue $a "MemoryDevices" 0) 0)))
                $mcEx = To-Int64 (Get-PropValue $a "MaxCapacityEx" 0) 0
                $mc   = To-Int64 (Get-PropValue $a "MaxCapacity" 0) 0
                if ($mcEx -gt 0) { $maxCapKB += $mcEx }
                elseif ($mc -gt 0) { $maxCapKB += $mc }
            }
        }
        if ($totalSlots -lt $mems.Count) { $totalSlots = $mems.Count }
        $biosMaxGB = 0.0
        if ($maxCapKB -gt 0) {
            $biosMaxGB = [Math]::Round(([double]$maxCapKB / 1048576.0), 0)
        }

        $sticks = New-Object System.Collections.Generic.List[object]
        $installedBytes = [int64]0
        $primaryRamType = "DDR4"
        $hasMismatchSpeed = $false
        $idx = 0

        foreach ($m in $mems) {
            $idx++
            $cap = To-Int64 (Get-PropValue $m "Capacity" 0) 0
            $installedBytes += $cap

            $rawVendor = [string](Get-PropValue $m "Manufacturer" "")
            $partNo    = Clean-HardwareString ([string](Get-PropValue $m "PartNumber" "")) "N/A"
            $serialNo  = Clean-HardwareString ([string](Get-PropValue $m "SerialNumber" "")) "N/A"
            $vendor    = Resolve-RamVendor -RawVendor $rawVendor -PartNumber $partNo

            $devLoc    = Clean-HardwareString ([string](Get-PropValue $m "DeviceLocator" "Slot $idx"))
            $bankLbl   = Clean-HardwareString ([string](Get-PropValue $m "BankLabel" "")) ""
            $slotName  = $devLoc
            if (-not [string]::IsNullOrWhiteSpace($bankLbl) -and $bankLbl -ne $devLoc) {
                $slotName = "$devLoc ($bankLbl)"
            }

            $spdRaw    = To-Int64 (Get-PropValue $m "Speed" 0) 0
            $cfgRaw    = To-Int64 (Get-PropValue $m "ConfiguredClockSpeed" 0) 0
            if ($spdRaw -lt 0 -or $spdRaw -gt 50000) { $spdRaw = 0 }
            if ($cfgRaw -lt 0 -or $cfgRaw -gt 50000) { $cfgRaw = 0 }
            $spd       = [int]$spdRaw
            $cfgSpd    = [int]$cfgRaw
            if ($cfgSpd -le 0) { $cfgSpd = $spd }
            if ($spd -le 0)    { $spd = $cfgSpd }

            $smType    = [int][Math]::Min([int64]255, [Math]::Max([int64]0, (To-Int64 (Get-PropValue $m "SMBIOSMemoryType" 0) 0)))
            $memType   = [int][Math]::Min([int64]255, [Math]::Max([int64]0, (To-Int64 (Get-PropValue $m "MemoryType" 0) 0)))
            $ddrType   = Resolve-SmbiosRamType -SmbiosType $smType -MemoryType $memType -Speed $spd
            if ($idx -eq 1) { $primaryRamType = $ddrType }

            $ffCode    = [int][Math]::Min([int64]255, [Math]::Max([int64]0, (To-Int64 (Get-PropValue $m "FormFactor" 0) 0)))
            $ff        = Resolve-RamFormFactor -FormFactor $ffCode
            $voltMv    = To-Int64 (Get-PropValue $m "ConfiguredVoltage" 0) 0
            $voltStr   = "Auto"
            if ($voltMv -gt 500 -and $voltMv -lt 5000) {
                $voltStr = ("{0:N2} V" -f ([double]$voltMv / 1000.0))
            }

            $dramBaseMHz = [Math]::Round($spd / 2.0, 0)
            $dramCfgMHz  = [Math]::Round($cfgSpd / 2.0, 0)
            $spdText     = "$spd MT/s (DRAM Clock: $dramBaseMHz MHz)"
            $cfgText     = "$cfgSpd MT/s (DRAM Clock: $dramCfgMHz MHz)"
            $speedNote   = U "\u0110\u1EA1t chu\u1EA9n t\u1ED1c \u0111\u1ED9"
            if ($spd -gt 0 -and $cfgSpd -gt 0 -and $cfgSpd -lt $spd) {
                $hasMismatchSpeed = $true
                $speedNote = U ("\u0110ang ch\u1EA1y $cfgSpd MT/s th\u1EA5p h\u01A1n th\u00F4ng s\u1ED1 thanh RAM ($spd MT/s) - C\u00F3 th\u1EC3 do ch\u01B0a b\u1EADt XMP/EXPO ho\u1EB7c gi\u1EDBi h\u1EA1n bus CPU/Main")
            }

            $sticks.Add([ordered]@{
                Index               = $idx
                Slot                = $slotName
                Vendor              = $vendor
                PartNumber          = $partNo
                SerialNumber        = $serialNo
                CapacityBytes       = $cap
                CapacityText        = (Format-BytesBinary $cap)
                RamType             = $ddrType
                FormFactor          = $ff
                Voltage             = $voltStr
                RatedSpeedMTs       = $spd
                RatedSpeedText      = $spdText
                ConfiguredSpeedMTs  = $cfgSpd
                ConfiguredSpeedText = $cfgText
                SpeedStatus         = $speedNote
            })
        }

        $visibleKB   = To-Int64 (Get-PropValue $os "TotalVisibleMemorySize" 0) 0
        $freeKB      = To-Int64 (Get-PropValue $os "FreePhysicalMemory" 0) 0
        $usableBytes = $visibleKB * 1024
        $freeBytes   = $freeKB * 1024
        if ($usableBytes -le 0) { $usableBytes = $installedBytes }
        $reservedBytes = [Math]::Max([int64]0, ($installedBytes - $usableBytes))
        $usedBytes     = [Math]::Max([int64]0, ($usableBytes - $freeBytes))
        $usedPct       = 0.0
        if ($usableBytes -gt 0) {
            $usedPct = [Math]::Round(([double]$usedBytes / [double]$usableBytes) * 100.0, 1)
        }

        $channelMode = "Single Channel"
        if ($sticks.Count -ge 4) { $channelMode = U "Dual / Quad Channel ($($sticks.Count) thanh)" }
        elseif ($sticks.Count -eq 2) { $channelMode = U "Dual Channel (2 thanh)" }
        elseif ($sticks.Count -eq 3) { $channelMode = U "Flex / Dual Channel (3 thanh)" }
        elseif ($sticks.Count -eq 1) { $channelMode = U "Single Channel (1 thanh - C\u00F3 th\u1EC3 g\u1EAFn th\u00EAm 1 thanh c\u00F9ng bus \u0111\u1EC3 ch\u1EA1y Dual Channel)" }

        $usedSlots = $sticks.Count
        $freeSlots = [Math]::Max(0, ($totalSlots - $usedSlots))

        $ramSummary = [ordered]@{
            InstalledBytes     = $installedBytes
            InstalledText      = (Format-BytesBinary $installedBytes)
            UsableBytes        = $usableBytes
            UsableText         = U ("{0} kh\u1EA3 d\u1EE5ng tr\u00EAn Windows (Ph\u1EA7n c\u1EE9ng / iGPU gi\u1EEF l\u1EA1i: {1})" -f (Format-BytesBinary $usableBytes), (Format-BytesBinary $reservedBytes))
            CurrentUsageText   = U ("\u0110ang d\u00F9ng: {0} ({1}%) | C\u00F2n tr\u1ED1ng: {2}" -f (Format-BytesBinary $usedBytes), $usedPct, (Format-BytesBinary $freeBytes))
            SlotsSummary       = U ("\u0110\u00E3 c\u1EAFm: $usedSlots / $totalSlots khe v\u1EADt l\u00FD (C\u00F2n tr\u1ED1ng: $freeSlots khe)")
            ChannelMode        = $channelMode
            PrimaryRamType     = $primaryRamType
            HasUnderclock      = $hasMismatchSpeed
            Sticks             = $sticks.ToArray()
        }

        # Mainboard & Upgrade Compatibility
        $boardVendor  = Clean-HardwareString ([string](Get-PropValue $bb "Manufacturer" ""))
        $boardProduct = Clean-HardwareString ([string](Get-PropValue $bb "Product" ""))
        $boardVer     = Clean-HardwareString ([string](Get-PropValue $bb "Version" ""))
        $boardSerial  = Clean-HardwareString ([string](Get-PropValue $bb "SerialNumber" ""))

        $isLap = $false
        if ($null -ne $SystemInfo) { $isLap = [bool](Get-PropValue $SystemInfo "IsLaptop" $false) }
        $cpuNameVal = ""
        $cpuSockVal = ""
        if ($null -ne $CpuInfo) {
            $cpuNameVal = [string](Get-PropValue $CpuInfo "Name" "")
            $cpuSockVal = [string](Get-PropValue $CpuInfo "SocketRaw" "")
        }

        $compat = Resolve-PlatformCompatibility `
            -BoardProduct $boardProduct `
            -BoardVendor $boardVendor `
            -CpuName $cpuNameVal `
            -CpuSocketRaw $cpuSockVal `
            -IsLaptop $isLap `
            -RamSlots $totalSlots `
            -DetectedRamType $primaryRamType `
            -BiosMaxRamGB $biosMaxGB

        $boardSummary = [ordered]@{
            Manufacturer         = $boardVendor
            Model                = $boardProduct
            Version              = $boardVer
            SerialNumber         = $boardSerial
            Chipset              = $compat.Chipset
            StandardSocket       = $compat.StandardSocket
            SupportedCpus        = $compat.SupportedCpus
            TotalRamSlots        = $totalSlots
            UsedRamSlots         = $usedSlots
            FreeRamSlots         = $freeSlots
            RamTypeSupported     = $compat.RamTypeSupported
            MinRamSupported      = $compat.MinRamSupported
            MaxRamSupported      = $compat.MaxRamSupported
            CompatibleRamVendors = $compat.CompatibleRamVendors
        }

        return @{
            Ram   = $ramSummary
            Board = $boardSummary
        }
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

function Collect-StorageInfo {
    param([AllowNull()][System.Collections.IDictionary]$Mock = $null)
    if ($null -ne $Mock -and $Mock.Contains("Storage")) { return $Mock["Storage"] }

    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        $disks = New-Object System.Collections.Generic.List[object]
        $physDisks = @()
        if ($Script:IsWindowsOs) {
            try {
                if (Get-Command Get-PhysicalDisk -ErrorAction SilentlyContinue) {
                    $physDisks = @(Get-PhysicalDisk -ErrorAction SilentlyContinue 2>$null)
                }
            } catch {
                $physDisks = @()
            }
        }

        if ($physDisks.Count -gt 0) {
            $dIdx = 0
            foreach ($pd in $physDisks) {
                $dIdx++
                $model   = Clean-HardwareString ([string](Get-PropValue $pd "FriendlyName" ""))
                $mfg     = Clean-HardwareString ([string](Get-PropValue $pd "Manufacturer" "")) ""
                $serial  = Clean-HardwareString ([string](Get-PropValue $pd "SerialNumber" "")) "N/A"
                $fw      = Clean-HardwareString ([string](Get-PropValue $pd "FirmwareVersion" "")) "N/A"
                $bus     = [string](Get-PropValue $pd "BusType" "Unknown")
                $media   = [string](Get-PropValue $pd "MediaType" "Unspecified")
                $spindle = To-Int64 (Get-PropValue $pd "SpindleSpeed" 0) 0
                $sizeB   = To-Double (Get-PropValue $pd "Size" 0) 0.0
                $health  = [string](Get-PropValue $pd "HealthStatus" "Unknown")

                if ([string]::IsNullOrWhiteSpace($mfg) -or $mfg -match '(?i)(NVMe|Standard disk|GenDisk)') {
                    $mfg = Resolve-UsbOrPciVendor -DeviceId "" -RawManufacturer "" -DeviceName $model
                    if ($mfg -match 'HID/OEM') {
                        if ($model -match '^(Samsung|WD|WDC|Kingston|Seagate|Crucial|CT\d|Micron|SK\s*hynix|HFS|HFM|KIOXIA|TOSHIBA|ADATA|LEXAR|Hikvision|SanDisk|Transcend|PNY|Intel|SOLIDIGM)') {
                            $mfg = $Matches[1]
                        } else {
                            $mfg = "Storage OEM"
                        }
                    }
                }

                $driveKind = "$media ($bus)"
                if ($bus -match 'NVMe') { $driveKind = "SSD NVMe PCIe" }
                elseif ($media -eq 'SSD') { $driveKind = "SSD $bus" }
                elseif ($media -eq 'HDD') {
                    if ($spindle -gt 0 -and $spindle -lt 30000) {
                        $driveKind = "HDD $bus ($spindle RPM)"
                    } else {
                        $driveKind = "HDD $bus"
                    }
                }

                $smartNotes = New-Object System.Collections.Generic.List[string]
                if ($health -eq "Healthy") { $smartNotes.Add((U "S\u1EE9c kh\u1ECFe: T\u1ED0T (Healthy)")) }
                else { $smartNotes.Add((U "S\u1EE9c kh\u1ECFe: $health")) }

                try {
                    if (Get-Command Get-StorageReliabilityCounter -ErrorAction SilentlyContinue) {
                        $rel = $pd | Get-StorageReliabilityCounter -ErrorAction SilentlyContinue 2>$null
                        if ($null -ne $rel) {
                            $tempRaw = Get-PropValue $rel "Temperature" $null
                            $pohRaw  = Get-PropValue $rel "PowerOnHours" $null
                            $wearRaw = Get-PropValue $rel "Wear" $null
                            if ($null -ne $tempRaw) {
                                $temp = To-Int64 $tempRaw -1
                                if ($temp -gt 0 -and $temp -lt 150) {
                                    $smartNotes.Add((U "Nhi\u1EC7t \u0111\u1ED9: $temp \u00B0C"))
                                }
                            }
                            if ($null -ne $pohRaw) {
                                $poh = To-Int64 $pohRaw -1
                                if ($poh -ge 0 -and $poh -lt 1000000) {
                                    $days = [Math]::Round(([double]$poh / 24.0), 1)
                                    $smartNotes.Add((U "\u0110\u00E3 ch\u1EA1y: $poh gi\u1EDD (~$days ng\u00E0y)"))
                                }
                            }
                            if ($null -ne $wearRaw) {
                                $wear = To-Int64 $wearRaw -1
                                if ($wear -ge 0 -and $wear -le 100) {
                                    $smartNotes.Add((U "\u0110\u1ED9 hao m\u00F2n: $wear%"))
                                }
                            }
                        }
                    }
                } catch { }

                $disks.Add([ordered]@{
                    Index        = $dIdx
                    Model        = $model
                    Vendor       = $mfg
                    Type         = $driveKind
                    SerialNumber = $serial
                    Firmware     = $fw
                    SizeBytes    = [int64]$sizeB
                    CapacityText = (Format-BytesDecimalAndBinary $sizeB)
                    SmartSummary = ($smartNotes -join " | ")
                    IsHealthy    = ($health -eq "Healthy")
                })
            }
        } else {
            # Fallback to Win32_DiskDrive
            $wmiDisks = @(Get-SafeCim -ClassName "Win32_DiskDrive")
            $dIdx = 0
            foreach ($wd in $wmiDisks) {
                $dIdx++
                $model  = Clean-HardwareString ([string](Get-PropValue $wd "Model" ""))
                $serial = Clean-HardwareString ([string](Get-PropValue $wd "SerialNumber" "")) "N/A"
                $iface  = Clean-HardwareString ([string](Get-PropValue $wd "InterfaceType" ""))
                $status = Clean-HardwareString ([string](Get-PropValue $wd "Status" "OK"))
                $sizeB  = To-Double (Get-PropValue $wd "Size" 0) 0.0
                $disks.Add([ordered]@{
                    Index        = $dIdx
                    Model        = $model
                    Vendor       = "Disk OEM"
                    Type         = $iface
                    SerialNumber = $serial
                    Firmware     = Clean-HardwareString ([string](Get-PropValue $wd "FirmwareRevision" "N/A"))
                    SizeBytes    = [int64]$sizeB
                    CapacityText = (Format-BytesDecimalAndBinary $sizeB)
                    SmartSummary = "WMI Status: $status"
                    IsHealthy    = ($status -eq "OK")
                })
            }
        }

        # Logical Partitions
        $volumes = New-Object System.Collections.Generic.List[object]
        $ldisks  = @(Get-SafeCim -ClassName "Win32_LogicalDisk" -Filter "DriveType=3 OR DriveType=2")
        foreach ($ld in $ldisks) {
            $devId = [string](Get-PropValue $ld "DeviceID" "")
            $label = Clean-HardwareString ([string](Get-PropValue $ld "VolumeName" "")) (U "Kh\u00F4ng t\u00EAn")
            $fs    = Clean-HardwareString ([string](Get-PropValue $ld "FileSystem" "RAW"))
            $sz    = To-Double (Get-PropValue $ld "Size" 0) 0.0
            $free  = To-Double (Get-PropValue $ld "FreeSpace" 0) 0.0
            $used  = [Math]::Max(0.0, ($sz - $free))
            $freePct = 0.0
            if ($sz -gt 0) { $freePct = [Math]::Round(($free / $sz) * 100.0, 1) }
            $dType = To-Int64 (Get-PropValue $ld "DriveType" 3) 3
            $kind  = U "\u1ED4 c\u1ED1 \u0111\u1ECBnh"
            if ($dType -eq 2) { $kind = U "USB / Th\u1EBB nh\u1EDB ngo\u00E0i" }

            $volumes.Add([ordered]@{
                Drive       = $devId
                Label       = $label
                Kind        = $kind
                FileSystem  = $fs
                TotalText   = (Format-BytesBinary $sz)
                UsedText    = (Format-BytesBinary $used)
                FreeText    = ("{0} ({1}%)" -f (Format-BytesBinary $free), $freePct)
            })
        }

        return [ordered]@{
            PhysicalDisks = $disks.ToArray()
            Volumes       = $volumes.ToArray()
        }
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

function Collect-GpuAndMonitorInfo {
    param(
        [int64]$UsableSystemRamBytes = 0,
        [AllowNull()][System.Collections.IDictionary]$Mock = $null
    )
    if ($null -ne $Mock -and $Mock.Contains("Gpu")) { return $Mock["Gpu"] }

    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        # Read true 64-bit VRAM via .NET Registry.LocalMachine.OpenSubKey so we NEVER touch
        # the SYSTEM-only 'Properties' subkey that causes Get-ChildItem SecurityException on PS 5.1!
        $regVramByDesc = @{}
        if ($Script:IsWindowsOs) {
            $dispSubPath = "SYSTEM\CurrentControlSet\Control\Class\{4d36e968-e325-11ce-bfc1-08002be10318}"
            $baseKey = $null
            try {
                $baseKey = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey($dispSubPath, $false)
                if ($null -ne $baseKey) {
                    foreach ($skName in @($baseKey.GetSubKeyNames())) {
                        if ($skName -notmatch '^\d{4}$') { continue }
                        $subKey = $null
                        try {
                            $subKey = $baseKey.OpenSubKey($skName, $false)
                            if ($null -ne $subKey) {
                                $desc  = [string]$subKey.GetValue("DriverDesc", "")
                                $qw    = $subKey.GetValue("HardwareInformation.qwMemorySize", $null)
                                $mem32 = $subKey.GetValue("HardwareInformation.MemorySize", $null)
                                $bytes = Convert-RegistryVramBytes $qw
                                if ($bytes -le 0) { $bytes = Convert-RegistryVramBytes $mem32 }
                                if (-not [string]::IsNullOrWhiteSpace($desc) -and $bytes -gt 0) {
                                    $keyDesc = $desc.Trim().ToUpperInvariant()
                                    if ((-not $regVramByDesc.ContainsKey($keyDesc)) -or ([int64]$regVramByDesc[$keyDesc] -lt $bytes)) {
                                        $regVramByDesc[$keyDesc] = $bytes
                                    }
                                }
                            }
                        } catch {
                        } finally {
                            if ($null -ne $subKey) { $subKey.Dispose() }
                        }
                    }
                }
            } catch {
            } finally {
                if ($null -ne $baseKey) { $baseKey.Dispose() }
            }
        }

        $sharedSysBytes = [int64]0
        if ($UsableSystemRamBytes -gt 0) {
            $sharedSysBytes = [int64][Math]::Floor([double]$UsableSystemRamBytes / 2.0)
        }

        $vcList = @(Get-SafeCim -ClassName "Win32_VideoController")
        $gpus   = New-Object System.Collections.Generic.List[object]
        $onboardSummaries  = New-Object System.Collections.Generic.List[string]
        $discreteSummaries = New-Object System.Collections.Generic.List[string]
        $gIdx = 0

        foreach ($vc in $vcList) {
            $gIdx++
            $name   = Clean-HardwareString ([string](Get-PropValue $vc "Name" ""))
            $vendor = Clean-HardwareString ([string](Get-PropValue $vc "AdapterCompatibility" ""))
            $pnpId  = [string](Get-PropValue $vc "PNPDeviceID" "")
            $drvVer = Clean-HardwareString ([string](Get-PropValue $vc "DriverVersion" "N/A"))
            $hRes   = To-Int64 (Get-PropValue $vc "CurrentHorizontalResolution" 0) 0
            $vRes   = To-Int64 (Get-PropValue $vc "CurrentVerticalResolution" 0) 0
            $hz     = To-Int64 (Get-PropValue $vc "CurrentRefreshRate" 0) 0
            if ($hz -lt 0 -or $hz -gt 1000) { $hz = 0 }

            $wmiBytes = To-Int64 (Get-PropValue $vc "AdapterRAM" 0) 0
            if ($wmiBytes -lt 0 -and $wmiBytes -ge -2147483648) {
                $wmiBytes = $wmiBytes + [int64]4294967296
            }
            $trueBytes = $wmiBytes
            $lookupKey = $name.ToUpperInvariant()
            if ($regVramByDesc.ContainsKey($lookupKey) -and [int64]$regVramByDesc[$lookupKey] -gt 0) {
                $trueBytes = [int64]$regVramByDesc[$lookupKey]
            }

            # Classify Onboard (iGPU) vs Discrete (dGPU) vs Virtual
            $role = "Onboard (iGPU)"
            $isVirtual = $false
            $isDiscrete = $false

            if ($name -match '(?i)(Microsoft Basic Display|Hyper-V|VMware|VirtualBox|QXL|Parsec|Citrix|TeamViewer|AnyDesk|Remote|Indirect Display)') {
                $role = U "Card hi\u1EC3n th\u1ECB \u1EA2o / Remote"
                $isVirtual = $true
            }
            elseif ($name -match '(?i)(NVIDIA|GeForce|Quadro|RTX|GTX|Tesla)' -or $pnpId -match '(?i)VEN_10DE') {
                $role = U "CARD R\u1EDCI (Discrete dGPU)"
                $isDiscrete = $true
            }
            elseif ($name -match '(?i)(Radeon\s+RX\s+\d|Radeon\s+Pro\s+|FirePro|Radeon\s+VII|Radeon\s+HD\s+[5678]\d{3}|Radeon\s+R[79]\s+)') {
                $role = U "CARD R\u1EDCI (Discrete dGPU)"
                $isDiscrete = $true
            }
            elseif ($name -match '(?i)Intel.*Arc\s+[AB]\d{3}') {
                $role = U "CARD R\u1EDCI (Discrete dGPU)"
                $isDiscrete = $true
            }
            else {
                $role = U "CARD ONBOARD T\u00CDCH H\u1EE2P (iGPU)"
            }

            $dedText   = Format-BytesBinary $trueBytes
            $shareText = Format-BytesBinary $sharedSysBytes
            $totBytes  = $trueBytes + $sharedSysBytes
            $totText   = Format-BytesBinary $totBytes

            if ($isVirtual) {
                $shareText = "N/A"
                $totText   = $dedText
            } elseif ($isDiscrete) {
                $discreteSummaries.Add((U "$name (VRAM r\u1EDDi: $dedText + Share t\u1ED1i \u0111a: $shareText = T\u1ED5ng: $totText)"))
            } else {
                $onboardSummaries.Add((U "$name (VRAM d\u00E0nh ri\u00EAng UMA: $dedText + Share RAM h\u1EC7 th\u1ED1ng: $shareText)"))
            }

            $resText = U "Ch\u01B0a xu\u1EA5t h\u00ECnh tr\u1EF1c ti\u1EBFp (Standby / Render Secondary)"
            if ($hRes -gt 0 -and $vRes -gt 0) {
                if ($hz -gt 0) {
                    $resText = "${hRes} x ${vRes} @ ${hz} Hz"
                } else {
                    $resText = "${hRes} x ${vRes}"
                }
            }

            $gpus.Add([ordered]@{
                Index               = $gIdx
                Name                = $name
                Vendor              = $vendor
                Role                = $role
                IsDiscrete          = $isDiscrete
                DedicatedVramBytes  = $trueBytes
                DedicatedVramText   = $dedText
                SharedMemoryBytes   = $sharedSysBytes
                SharedMemoryText    = $shareText
                TotalGraphicsText   = $totText
                ResolutionAndHz     = $resText
                DriverVersion       = $drvVer
            })
        }

        # Connected Monitors via EDID (WmiMonitorID)
        $monitors = New-Object System.Collections.Generic.List[object]
        $edidList = @(Get-SafeCim -ClassName "WmiMonitorID" -Namespace "root\wmi")
        foreach ($ed in $edidList) {
            $mfgBytes  = Get-PropValue $ed "ManufacturerName" $null
            $nameBytes = Get-PropValue $ed "UserFriendlyName" $null
            $serBytes  = Get-PropValue $ed "SerialNumberID" $null
            $yr        = To-Int64 (Get-PropValue $ed "YearOfManufacture" 0) 0

            $mfgCode = ""
            if ($null -ne $mfgBytes) {
                $chars = @($mfgBytes | ForEach-Object { To-Int64 $_ 0 } | Where-Object { $_ -ge 32 -and $_ -le 126 } | ForEach-Object { [char][int]$_ })
                $mfgCode = -join $chars
            }
            $monName = ""
            if ($null -ne $nameBytes) {
                $chars = @($nameBytes | ForEach-Object { To-Int64 $_ 0 } | Where-Object { $_ -ge 32 -and $_ -le 126 } | ForEach-Object { [char][int]$_ })
                $monName = (-join $chars).Trim()
            }
            $monSer = ""
            if ($null -ne $serBytes) {
                $chars = @($serBytes | ForEach-Object { To-Int64 $_ 0 } | Where-Object { $_ -ge 32 -and $_ -le 126 } | ForEach-Object { [char][int]$_ })
                $monSer = (-join $chars).Trim()
            }
            $vendorFull = Resolve-EdidManufacturer $mfgCode
            if ([string]::IsNullOrWhiteSpace($monName)) { $monName = U "M\u00E0n h\u00ECnh t\u00EDch h\u1EE3p / Generic Panel" }
            if ([string]::IsNullOrWhiteSpace($monSer))  { $monSer = "N/A" }

            $monitors.Add([ordered]@{
                Vendor = $vendorFull
                Model  = $monName
                Serial = $monSer
                Year   = $yr
            })
        }

        $onboardLine = U "Kh\u00F4ng c\u00F3 Card Onboard (CPU d\u00F2ng F/X kh\u00F4ng t\u00EDch h\u1EE3p iGPU ho\u1EB7c \u0111\u00E3 t\u1EAFt trong BIOS)"
        if ($onboardSummaries.Count -gt 0) { $onboardLine = ($onboardSummaries -join " ; ") }

        $discreteLine = U "Kh\u00F4ng l\u1EAFp Card \u0111\u1ED3 h\u1ECDa r\u1EDDi (M\u00E1y ch\u1EC9 s\u1EED d\u1EE5ng GPU t\u00EDch h\u1EE3p Onboard)"
        if ($discreteSummaries.Count -gt 0) { $discreteLine = ($discreteSummaries -join " ; ") }

        return [ordered]@{
            OnboardSummary    = $onboardLine
            SharedRamSummary  = U ("T\u1ED1i \u0111a {0} (Windows t\u1EF1 \u0111\u1ED9ng c\u1EA5p ph\u00E1t \u0111\u1ED9ng t\u1EEB ~50% RAM h\u1EC7 th\u1ED1ng khi c\u1EA7n)" -f (Format-BytesBinary $sharedSysBytes))
            DiscreteSummary   = $discreteLine
            Adapters          = $gpus.ToArray()
            Monitors          = $monitors.ToArray()
        }
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

function Get-BusReportedDeviceName {
    param([string]$InstanceId, [string]$FallbackName)
    if (-not $Script:IsWindowsOs -or [string]::IsNullOrWhiteSpace($InstanceId)) {
        return $FallbackName
    }
    $oldEap  = $ErrorActionPreference
    $oldWarn = $WarningPreference
    $ErrorActionPreference = "SilentlyContinue"
    $WarningPreference     = "SilentlyContinue"
    try {
        if (Get-Command Get-PnpDeviceProperty -ErrorAction SilentlyContinue) {
            $prop = Get-PnpDeviceProperty -InstanceId $InstanceId -KeyName "DEVPKEY_Device_BusReportedDeviceDesc" -ErrorAction SilentlyContinue 2>$null
            if ($null -ne $prop) {
                $rawData = Get-PropValue $prop "Data" $null
                if ($null -ne $rawData -and -not [string]::IsNullOrWhiteSpace([string]$rawData)) {
                    $busDesc = ([string]$rawData).Trim()
                    if ($busDesc.Length -ge 3 -and $busDesc -notmatch '(?i)^(USB Composite Device|USB Input Device)$') {
                        return $busDesc
                    }
                }
            }
        }
    } catch {
    } finally {
        $ErrorActionPreference = $oldEap
        $WarningPreference     = $oldWarn
    }
    return $FallbackName
}

function Resolve-ConnectionBusLabel {
    param([AllowNull()][string]$DeviceId)
    if ([string]::IsNullOrWhiteSpace($DeviceId)) { return "System" }
    if ($DeviceId -match '^(USB|HID\\VID_)')       { return "USB / 2.4GHz Receiver" }
    if ($DeviceId -match '^(BTH|BTHENUM|HID\\\{00001124)') { return "Bluetooth" }
    if ($DeviceId -match '^(ACPI|PS2)')           { return (U "T\u00EDch h\u1EE3p trong m\u00E1y (PS/2 / Internal)") }
    if ($DeviceId -match '^PCI\\')                { return "PCI Express" }
    if ($DeviceId -match '^SWD\\MMDEVAPI')        { return "Audio Jack / Endpoint" }
    if ($DeviceId -match '^HDAUDIO\\')            { return "HD Audio Onboard" }
    return "System Bus"
}

function Collect-PeripheralsInfo {
    param([AllowNull()][System.Collections.IDictionary]$Mock = $null)
    if ($null -ne $Mock -and $Mock.Contains("Peripherals")) { return $Mock["Peripherals"] }

    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        $items = New-Object System.Collections.Generic.List[object]
        $seenKeys = @{}

        $pnpEntities = @(Get-SafeCim -ClassName "Win32_PnPEntity" -Filter "Status='OK'")
        foreach ($dev in $pnpEntities) {
            $pnpClass = [string](Get-PropValue $dev "PNPClass" "")
            $name     = Clean-HardwareString ([string](Get-PropValue $dev "Name" "")) ""
            $devId    = [string](Get-PropValue $dev "DeviceID" "")
            $rawMfg   = [string](Get-PropValue $dev "Manufacturer" "")

            if ([string]::IsNullOrWhiteSpace($name)) { continue }

            $category = ""
            switch -Regex ($pnpClass) {
                '^Keyboard$'      { $category = U "B\u00E0n ph\u00EDm (Keyboard)" }
                '^Mouse$'         { $category = U "Chu\u1ED9t (Mouse)" }
                '^AudioEndpoint$' { $category = U "Loa / Tai nghe / Micro (Audio)" }
                '^MEDIA$'         {
                    if ($name -notmatch '(?i)(Microsoft Streaming|Wave|Proxy)') {
                        $category = U "Chip \u00C2m thanh / Thi\u1EBFt b\u1ECB Audio"
                    }
                }
                '^(Camera|Image)$' { $category = U "Webcam / M\u00E1y \u1EA3nh / Scanner" }
                '^Printer$'       {
                    if ($name -notmatch '(?i)(Microsoft Print to PDF|Microsoft XPS|OneNote|Fax|Root Print Queue)') {
                        $category = U "M\u00E1y in (Printer)"
                    }
                }
                '^Bluetooth$'     {
                    if ($name -notmatch '(?i)(Enumerator|RFCOMM|Service|Protocol|Transport)') {
                        $category = U "Thi\u1EBFt b\u1ECB Bluetooth"
                    }
                }
            }

            if ([string]::IsNullOrEmpty($category)) { continue }

            $realName = Get-BusReportedDeviceName -InstanceId $devId -FallbackName $name
            if ($realName -ne $name -and $name -notmatch [regex]::Escape($realName)) {
                $displayName = "$realName ($name)"
            } else {
                $displayName = $realName
            }

            $vendor = Resolve-UsbOrPciVendor -DeviceId $devId -RawManufacturer $rawMfg -DeviceName $displayName
            $conn   = Resolve-ConnectionBusLabel -DeviceId $devId

            # Deduplicate multi-interface USB HID siblings with identical category + display name + VID
            $vidPart = ""
            if ($devId -match '(VID_[0-9A-Fa-f]{4}&PID_[0-9A-Fa-f]{4})') {
                $vidPart = $Matches[1].ToUpperInvariant()
            }
            $dedupKey = "$category|$displayName|$vidPart"
            if ($seenKeys.ContainsKey($dedupKey)) { continue }
            $seenKeys[$dedupKey] = $true

            $items.Add([ordered]@{
                Category   = $category
                Name       = $displayName
                Vendor     = $vendor
                Connection = $conn
                DeviceId   = $devId
            })
        }

        # Active Network Adapters (LAN / Wi-Fi)
        $netList = New-Object System.Collections.Generic.List[object]
        $nics = @(Get-SafeCim -ClassName "Win32_NetworkAdapter" -Filter "PhysicalAdapter=True")
        $nicCfgs = @{}
        foreach ($cfg in @(Get-SafeCim -ClassName "Win32_NetworkAdapterConfiguration" -Filter "IPEnabled=True")) {
            $idxKey = To-Int64 (Get-PropValue $cfg "Index" -1) -1
            if ($idxKey -ge 0) { $nicCfgs[$idxKey] = $cfg }
        }

        foreach ($nic in $nics) {
            $nName = Clean-HardwareString ([string](Get-PropValue $nic "Name" "")) ""
            if ([string]::IsNullOrWhiteSpace($nName)) { continue }
            if ($nName -match '(?i)(Virtual|WAN Miniport|TAP-Windows|Hyper-V|VMware|Loopback|Bluetooth Device \(Personal Area\))') { continue }

            $idxKey   = To-Int64 (Get-PropValue $nic "Index" -1) -1
            $mac      = Clean-HardwareString ([string](Get-PropValue $nic "MACAddress" "N/A"))
            $pnpId    = [string](Get-PropValue $nic "PNPDeviceID" "")
            $rawMfg   = [string](Get-PropValue $nic "Manufacturer" "")
            $vendor   = Resolve-UsbOrPciVendor -DeviceId $pnpId -RawManufacturer $rawMfg -DeviceName $nName
            $spdBits  = To-Double (Get-PropValue $nic "Speed" 0) 0.0
            $netConn  = To-Int64 (Get-PropValue $nic "NetConnectionStatus" 0) 0

            $spdStr = U "Ng\u1EAFt k\u1EBFt n\u1ED1i"
            if ($netConn -eq 2) {
                if ($spdBits -ge 1000000000 -and $spdBits -lt 1000000000000) {
                    $spdStr = U ("{0:N1} Gbps (\u0110ang k\u1EBFt n\u1ED1i)" -f ($spdBits / 1000000000.0))
                } elseif ($spdBits -ge 1000000 -and $spdBits -lt 1000000000) {
                    $spdStr = U ("{0:N0} Mbps (\u0110ang k\u1EBFt n\u1ED1i)" -f ($spdBits / 1000000.0))
                } else {
                    $spdStr = U "\u0110ang k\u1EBFt n\u1ED1i"
                }
            }

            $ipText = U "Ch\u01B0a c\u1EA5p IP"
            if ($nicCfgs.ContainsKey($idxKey)) {
                $ips = @(Get-PropValue $nicCfgs[$idxKey] "IPAddress" @())
                $ipv4 = @($ips | Where-Object { $_ -match '^\d+\.\d+\.\d+\.\d+$' })
                if ($ipv4.Count -gt 0) { $ipText = ($ipv4 -join ", ") }
            }

            $netList.Add([ordered]@{
                Name      = $nName
                Vendor    = $vendor
                MAC       = $mac
                IPv4      = $ipText
                LinkSpeed = $spdStr
            })
        }

        return [ordered]@{
            Devices         = $items.ToArray()
            NetworkAdapters = $netList.ToArray()
        }
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

# ---------------------------------------------------------------------------
# 7. HARDWARE CONSOLE DISPLAY FUNCTIONS
# ---------------------------------------------------------------------------
function Show-HardwareOverviewReport {
    param([string]$Scope = "Full")

    $Script:AuditCache.CollectedAt = Get-Date
    if ($null -eq $Script:AuditCache.System) {
        $Script:AuditCache.System = Collect-SystemAndOsInfo
    }
    if ($null -eq $Script:AuditCache.Cpu) {
        $Script:AuditCache.Cpu = Collect-CpuInfo
    }
    if ($null -eq $Script:AuditCache.Ram -or $null -eq $Script:AuditCache.Board) {
        $rb = Collect-RamAndBoardInfo -SystemInfo $Script:AuditCache.System -CpuInfo $Script:AuditCache.Cpu
        $Script:AuditCache.Ram   = $rb.Ram
        $Script:AuditCache.Board = $rb.Board
    }

    $sys = $Script:AuditCache.System
    $cpu = $Script:AuditCache.Cpu
    $brd = $Script:AuditCache.Board
    $ram = $Script:AuditCache.Ram

    if ($Scope -in @("Full", "CoreUpgrade")) {
        Write-SectionHeader -Title (U "1. TH\u00D4NG TIN \u0110\u1ECANH DANH M\u00C1Y T\u00CDNH, H\u1EC6 \u0110I\u1EC0U H\u00C0NH & BIOS") `
            -Subtitle (U "Ki\u1EC3m tra H\u00E3ng, Model, M\u00E3 m\u00E1y SKU, Serial Number, B\u1EA3n ch\u1EA5t m\u00E1y v\u1EADt l\u00FD/m\u00E1y \u1EA3o & Pin")

        $vmTone = "Good"
        if ($sys.IsVirtual) { $vmTone = "Bad" }
        Write-KeyValueTable -Rows @(
            (New-KvRow (U "T\u00EAn m\u00E1y t\u00EDnh (Computer Name)") $sys.ComputerName "Accent")
            (New-KvRow (U "H\u00E3ng s\u1EA3n xu\u1EA5t (Manufacturer)") $sys.Manufacturer "Good")
            (New-KvRow (U "T\u00EAn Model m\u00E1y") $sys.Model "Accent")
            (New-KvRow (U "T\u00EAn m\u00E3 / D\u00F2ng m\u00E1y (Family)") $sys.SystemFamily)
            (New-KvRow (U "M\u00E3 m\u00E1y / Part Number (SKU)") $sys.SystemSKU "Accent")
            (New-KvRow (U "S\u1ED1 Serial / Service Tag (BIOS)") $sys.SerialNumber "Warn")
            (New-KvRow (U "M\u00E3 \u0111\u1ECBnh danh ph\u1EA7n c\u1EE9ng (UUID)") $sys.UUID "Muted")
            (New-KvRow (U "Ki\u1EC3u th\u00E2n m\u00E1y & B\u1EA3n ch\u1EA5t") "$($sys.ChassisType)  |  $($sys.MachineNature)" $vmTone)
            (New-KvRow (U "Phi\u00EAn b\u1EA3n BIOS / UEFI") $sys.BiosInfo)
            (New-KvRow (U "Chu\u1EA9n Boot, Secure Boot & TPM") $sys.BootAndSecurity)
            (New-KvRow (U "H\u1EC7 \u0111i\u1EC1u h\u00E0nh & Th\u1EDDi \u0111i\u1EC3m c\u00E0i") (U "$($sys.OsFullName)  |  C\u00E0i ng\u00E0y: $($sys.OsInstallDate)"))
            (New-KvRow (U "Th\u1EDDi gian ho\u1EA1t \u0111\u1ED9ng & Pin") "Uptime: $($sys.Uptime)  |  $($sys.BatteryInfo)")
        )

        Write-SectionHeader -Title (U "2. VI X\u1EEC L\u00DD (CHIP CPU) & XUNG NH\u1ECAP TH\u1EF0C T\u1EBE / T\u1ED0I \u0110A")
        Write-KeyValueTable -Rows @(
            (New-KvRow (U "T\u00EAn Vi x\u1EED l\u00FD (CPU Model)") $cpu.Name "Accent")
            (New-KvRow (U "H\u00E3ng s\u1EA3n xu\u1EA5t Chip") $cpu.Vendor)
            (New-KvRow (U "S\u1ED1 Nh\u00E2n / S\u1ED1 Lu\u1ED3ng") $cpu.CoresThreads "Good")
            (New-KvRow (U "Socket CPU khai b\u00E1o") $cpu.SocketRaw)
            (New-KvRow (U "Xung nh\u1ECBp C\u01A1 b\u1EA3n (Base Clock)") $cpu.BaseClockText)
            (New-KvRow (U "Xung nh\u1ECBp Hi\u1EC7n t\u1EA1i (Live Clock)") $cpu.CurrentClockText "Good")
            (New-KvRow (U "Xung nh\u1ECBp T\u1ED1i \u0111a (Maximum Clock)") $cpu.MaxClockText "Accent")
            (New-KvRow (U "B\u1ED9 nh\u1EDB \u0111\u1EC7m (Cache) & \u1EA2o h\u00F3a") (U "$($cpu.CacheText)  |  \u1EA2o h\u00F3a: $($cpu.Virtualization)"))
        )

        Write-SectionHeader -Title (U "3. BO M\u1EA0CH CH\u1EE6 (MAINBOARD) & KH\u1EA2 N\u0102NG H\u1ED6 TR\u1EE2 N\u00C2NG C\u1EA4P CHIP / RAM") `
            -Subtitle (U "\u0110\u1ED1i chi\u1EBFu tr\u1EF1c ti\u1EBFp SMBIOS ph\u1EA7n c\u1EE9ng + C\u01A1 s\u1EDF d\u1EEF li\u1EC7u chu\u1EA9n Socket & Chipset Intel/AMD")
        Write-KeyValueTable -Rows @(
            (New-KvRow (U "H\u00E3ng & T\u00EAn Mainboard") (U "$($brd.Manufacturer)  \u2014  $($brd.Model) (Ver: $($brd.Version))") "Accent")
            (New-KvRow (U "Serial Mainboard") $brd.SerialNumber "Muted")
            (New-KvRow (U "Chipset & Socket chu\u1EA9n") "$($brd.Chipset)  |  $($brd.StandardSocket)" "Good")
            (New-KvRow (U "H\u1ED7 tr\u1EE3 c\u00E1c d\u00F2ng / \u0111\u1EDDi CPU") $brd.SupportedCpus "Accent")
            (New-KvRow (U "S\u1ED1 khe c\u1EAFm RAM tr\u00EAn Main") (U "T\u1ED5ng $($brd.TotalRamSlots) khe v\u1EADt l\u00FD (\u0110ang c\u1EAFm: $($brd.UsedRamSlots) khe | C\u00F2n tr\u1ED1ng: $($brd.FreeRamSlots) khe \u2014 Chu\u1EA9n $($brd.RamTypeSupported))") "Good")
            (New-KvRow (U "RAM T\u1ED1i thi\u1EC3u h\u1ED7 tr\u1EE3") $brd.MinRamSupported)
            (New-KvRow (U "RAM T\u1ED1i \u0111a h\u1ED7 tr\u1EE3") $brd.MaxRamSupported "Accent")
            (New-KvRow (U "C\u00E1c h\u00E3ng RAM t\u01B0\u01A1ng th\u00EDch") $brd.CompatibleRamVendors)
        )

        Write-SectionHeader -Title (U "4. B\u1ED8 NH\u1EDA RAM T\u1ED4NG H\u1EE2P & CHI TI\u1EBET T\u1EEANG THANH (XUNG G\u1ED0C vs XUNG M\u00C1Y \u0110\u1ECCC)")
        $ramTone = "Good"
        if ($ram.HasUnderclock) { $ramTone = "Warn" }
        $ramRows = New-Object System.Collections.Generic.List[object]
        $ramRows.Add((New-KvRow (U "T\u1ED5ng RAM v\u1EADt l\u00FD l\u1EAFp \u0111\u1EB7t") $ram.InstalledText "Accent"))
        $ramRows.Add((New-KvRow (U "Dung l\u01B0\u1EE3ng RAM m\u00E1y \u0111\u1ECDc th\u1EF1c t\u1EBF") $ram.UsableText "Good"))
        $ramRows.Add((New-KvRow (U "M\u1EE9c s\u1EED d\u1EE5ng RAM hi\u1EC7n t\u1EA1i") $ram.CurrentUsageText))
        $ramRows.Add((New-KvRow (U "Khe c\u1EAFm & Ch\u1EBF \u0111\u1ED9 k\u00EAnh (Channel)") "$($ram.SlotsSummary)  |  $($ram.ChannelMode)" $ramTone))

        foreach ($st in $ram.Sticks) {
            $stTone = "Good"
            if ($st.ConfiguredSpeedMTs -lt $st.RatedSpeedMTs) { $stTone = "Warn" }
            $detail = U ("H\u00E3ng: {0} | M\u00E3 Part: {1} | Serial: {2}`nDung l\u01B0\u1EE3ng: {3} ({4} - {5}, \u0110i\u1EC7n \u00E1p: {6})`nXung g\u1ED1c thanh RAM: {7}`nXung m\u00E1y \u0111ang \u0111\u1ECDc : {8}`n\u0110\u00E1nh gi\u00E1 t\u1ED1c \u0111\u1ED9   : {9}" -f `
                $st.Vendor, $st.PartNumber, $st.SerialNumber, `
                $st.CapacityText, $st.RamType, $st.FormFactor, $st.Voltage, `
                $st.RatedSpeedText, $st.ConfiguredSpeedText, $st.SpeedStatus)
            $ramRows.Add((New-KvRow (U "Thanh RAM #$($st.Index) [$($st.Slot)]") $detail $stTone))
        }
        Write-KeyValueTable -Rows $ramRows.ToArray()
    }

    if ($Scope -in @("Full", "StorageGpuDevices")) {
        if ($null -eq $Script:AuditCache.Storage) {
            $Script:AuditCache.Storage = Collect-StorageInfo
        }
        if ($null -eq $Script:AuditCache.Gpu) {
            $usableRam = [int64]0
            if ($null -ne $Script:AuditCache.Ram) { $usableRam = [int64]$Script:AuditCache.Ram.UsableBytes }
            $Script:AuditCache.Gpu = Collect-GpuAndMonitorInfo -UsableSystemRamBytes $usableRam
        }
        if ($null -eq $Script:AuditCache.Peripherals) {
            $Script:AuditCache.Peripherals = Collect-PeripheralsInfo
        }

        $sto = $Script:AuditCache.Storage
        $gpu = $Script:AuditCache.Gpu
        $per = $Script:AuditCache.Peripherals

        Write-SectionHeader -Title (U "5. \u1ED4 C\u1EE8NG V\u1EACT L\u00DD (S.M.A.R.T / GI\u1EDC CH\u1EA0Y) & PH\u00C2N V\u00D9NG L\u01AFU TR\u1EEE")
        $diskRows = New-Object System.Collections.Generic.List[object]
        foreach ($d in $sto.PhysicalDisks) {
            $dTone = "Good"
            if (-not $d.IsHealthy) { $dTone = "Warn" }
            $dInfo = U ("T\u00EAn \u1ED5 c\u1EE9ng : {0} (H\u00E3ng: {1}) | Chu\u1EA9n: {2}`nDung l\u01B0\u1EE3ng : {3}`nSerial / FW: {4} (FW: {5})`nT\u00ECnh tr\u1EA1ng : {6}" -f `
                $d.Model, $d.Vendor, $d.Type, $d.CapacityText, $d.SerialNumber, $d.Firmware, $d.SmartSummary)
            $diskRows.Add((New-KvRow (U "\u1ED4 c\u1EE9ng v\u1EADt l\u00FD #$($d.Index)") $dInfo $dTone))
        }
        foreach ($v in $sto.Volumes) {
            $vInfo = U ("Nh\u00E3n: {0} ({1} - {2}) | T\u1ED5ng m\u00E1y \u0111\u1ECDc: {3} | \u0110\u00E3 d\u00F9ng: {4} | C\u00F2n tr\u1ED1ng: {5}" -f `
                $v.Label, $v.Kind, $v.FileSystem, $v.TotalText, $v.UsedText, $v.FreeText)
            $diskRows.Add((New-KvRow (U "Ph\u00E2n v\u00F9ng $($v.Drive)") $vInfo))
        }
        Write-KeyValueTable -Rows $diskRows.ToArray()

        Write-SectionHeader -Title (U "6. CARD \u0110\u1ED2 H\u1ECCA (T\u00C1CH B\u1EA0CH ONBOARD, SHARE RAM & CARD R\u1EDCI 64-BIT) & M\u00C0N H\u00CCNH")
        $gpuRows = New-Object System.Collections.Generic.List[object]
        $gpuRows.Add((New-KvRow (U "T\u1ED5ng h\u1EE3p Card Onboard (iGPU)") $gpu.OnboardSummary "Accent"))
        $gpuRows.Add((New-KvRow (U "B\u1ED9 nh\u1EDB \u0110\u1ED3 h\u1ECDa Share t\u1EEB RAM") $gpu.SharedRamSummary))
        $dGpuTone = "Good"
        if ($gpu.DiscreteSummary -match (U 'Kh\u00F4ng l\u1EAFp')) { $dGpuTone = "Muted" }
        $gpuRows.Add((New-KvRow (U "T\u1ED5ng h\u1EE3p Card \u0110\u1ED3 h\u1ECDa R\u1EDDi (dGPU)") $gpu.DiscreteSummary $dGpuTone))

        foreach ($g in $gpu.Adapters) {
            $gTone = "Accent"
            if ($g.IsDiscrete) { $gTone = "Good" }
            $gInfo = U ("Ph\u00E2n lo\u1EA1i : {0} | H\u00E3ng: {1}`nVRAM Ri\u00EAng: {2} | VRAM Share t\u1EEB RAM: {3} | T\u1ED5ng \u0110\u1ED3 h\u1ECDa: {4}`nHi\u1EC3n th\u1ECB  : {5} | Driver: {6}" -f `
                $g.Role, $g.Vendor, $g.DedicatedVramText, $g.SharedMemoryText, $g.TotalGraphicsText, $g.ResolutionAndHz, $g.DriverVersion)
            $gpuRows.Add((New-KvRow "GPU #$($g.Index): $($g.Name)" $gInfo $gTone))
        }
        $mIdx = 0
        foreach ($mon in $gpu.Monitors) {
            $mIdx++
            $gpuRows.Add((New-KvRow (U "M\u00E0n h\u00ECnh k\u1EBFt n\u1ED1i #$mIdx") (U "H\u00E3ng: $($mon.Vendor) | Model: $($mon.Model) | Serial: $($mon.Serial) | N\u0103m SX: $($mon.Year)")))
        }
        Write-KeyValueTable -Rows $gpuRows.ToArray()

        Write-SectionHeader -Title (U "7. C\u00C1C THI\u1EBET B\u1ECA NGO\u1EA0I VI & M\u1EA0NG \u0110ANG K\u1EBET N\u1ED0I (B\u00C0N PH\u00CDM, CHU\u1ED8T, LOA, TAI NGHE...)")
        $perRows = New-Object System.Collections.Generic.List[object]
        if ($per.Devices.Count -eq 0) {
            $perRows.Add((New-KvRow (U "Thi\u1EBFt b\u1ECB ngo\u1EA1i vi") (U "Kh\u00F4ng ghi nh\u1EADn thi\u1EBFt b\u1ECB ngo\u1EA1i vi PnP ho\u1EA1t \u0111\u1ED9ng") "Muted"))
        } else {
            foreach ($dv in $per.Devices) {
                $perRows.Add((New-KvRow $dv.Category (U "T\u00EAn: $($dv.Name)  |  H\u00E3ng: $($dv.Vendor)  |  K\u1EBFt n\u1ED1i: $($dv.Connection)")))
            }
        }
        foreach ($nic in $per.NetworkAdapters) {
            $nicTone = "Muted"
            if ($nic.LinkSpeed -match (U '\u0110ang k\u1EBFt n\u1ED1i')) { $nicTone = "Good" }
            $perRows.Add((New-KvRow (U "Card M\u1EA1ng LAN / Wi-Fi") (U "$($nic.Name) (H\u00E3ng: $($nic.Vendor))`nMAC: $($nic.MAC) | IPv4: $($nic.IPv4) | Tr\u1EA1ng th\u00E1i: $($nic.LinkSpeed)") $nicTone))
        }
        Write-KeyValueTable -Rows $perRows.ToArray()
    }
}

# ---------------------------------------------------------------------------
# 8. SOFTWARE LICENSE & AUTHENTICODE FORENSIC AUDIT ENGINE
# ---------------------------------------------------------------------------
function Get-FileSignatureSummary {
    param([AllowNull()][string]$FilePath)
    if ([string]::IsNullOrWhiteSpace($FilePath) -or (-not (Test-Path -LiteralPath $FilePath -PathType Leaf -ErrorAction SilentlyContinue))) {
        return [ordered]@{
            Exists    = $false
            Status    = "Missing"
            Signer    = ""
            IsValid   = $false
            IsTampered = $false
            Label     = U "Kh\u00F4ng t\u00ECm th\u1EA5y file th\u1EF1c thi \u0111\u1EC3 \u0111\u1ED1i chi\u1EBFu ch\u1EEF k\u00FD"
        }
    }
    if (-not $Script:IsWindowsOs) {
        return [ordered]@{
            Exists    = $true
            Status    = "UnsupportedOS"
            Signer    = ""
            IsValid   = $false
            IsTampered = $false
            Label     = "Non-Windows Host"
        }
    }
    try {
        $sig = Get-AuthenticodeSignature -LiteralPath $FilePath -ErrorAction SilentlyContinue 2>$null
        if ($null -eq $sig) { throw "SigNull" }
        $st  = [string]$sig.Status
        $subj = ""
        if ($null -ne $sig.SignerCertificate -and -not [string]::IsNullOrWhiteSpace($sig.SignerCertificate.Subject)) {
            $subj = $sig.SignerCertificate.Subject
            if ($subj -match 'CN=([^,]+)') {
                $subj = $Matches[1].Trim('"').Trim()
            }
        }
        if ($st -eq "Valid") {
            return [ordered]@{
                Exists     = $true
                Status     = "Valid"
                Signer     = $subj
                IsValid    = $true
                IsTampered = $false
                Label      = U "Ch\u1EEF k\u00FD s\u1ED1 H\u1EE2P L\u1EC6 ($subj)"
            }
        }
        if ($st -in @("HashMismatch", "InvalidSignature")) {
            return [ordered]@{
                Exists     = $true
                Status     = $st
                Signer     = $subj
                IsValid    = $false
                IsTampered = $true
                Label      = U "CH\u1EEE K\u00DD S\u1ED0 B\u1ECA H\u1ECENG / \u0110\u00C3 B\u1ECA S\u1EECA \u0110\u1ED4I ($st - Nghi v\u1EA5n Patch/Crack!)"
            }
        }
        if ($st -eq "NotSigned") {
            return [ordered]@{
                Exists     = $true
                Status     = "NotSigned"
                Signer     = ""
                IsValid    = $false
                IsTampered = $false
                Label      = U "Kh\u00F4ng c\u00F3 ch\u1EEF k\u00FD s\u1ED1 (Unsigned)"
            }
        }
        return [ordered]@{
            Exists     = $true
            Status     = $st
            Signer     = $subj
            IsValid    = $false
            IsTampered = $false
            Label      = U "Tr\u1EA1ng th\u00E1i ch\u1EEF k\u00FD: $st ($subj)"
        }
    } catch {
        return [ordered]@{
            Exists     = $true
            Status     = "Error"
            Signer     = ""
            IsValid    = $false
            IsTampered = $false
            Label      = U "Kh\u00F4ng \u0111\u1ECDc \u0111\u01B0\u1EE3c ch\u1EEF k\u00FD s\u1ED1"
        }
    }
}

function Get-HostsBlockedDomains {
    if (-not $Script:IsWindowsOs) { return @() }
    $hostsPath = Join-Path $env:SystemRoot "System32\drivers\etc\hosts"
    if (-not (Test-Path -LiteralPath $hostsPath -ErrorAction SilentlyContinue)) { return @() }
    $entries = New-Object System.Collections.Generic.List[string]
    try {
        $lines = @(Get-Content -LiteralPath $hostsPath -ErrorAction Stop)
        foreach ($ln in $lines) {
            $trim = $ln.Trim()
            if ([string]::IsNullOrEmpty($trim) -or $trim.StartsWith("#")) { continue }
            if ($trim -match '^(?:0\.0\.0\.0|127\.\d+\.\d+\.\d+|::1?)\s+([^\s#]+)') {
                $dom = $Matches[1].Trim().ToLowerInvariant()
                if ($dom -notin @("localhost", "localhost.localdomain", "local")) {
                    $entries.Add($dom)
                }
            }
        }
    } catch { }
    return $entries.ToArray()
}

function Resolve-ExeFromDisplayIcon {
    param([AllowNull()][string]$DisplayIcon, [AllowNull()][string]$InstallLocation)
    if (-not [string]::IsNullOrWhiteSpace($DisplayIcon)) {
        $cand = $DisplayIcon.Trim()
        # Strip trailing icon index e.g. "C:\App\app.exe,0" or C:\App\app.exe,-1
        $cand = $cand -replace ',\s*-?\d+\s*$', ''
        $cand = $cand.Trim('"').Trim()
        if ($cand.EndsWith(".exe", [System.StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $cand -PathType Leaf)) {
            if ($cand -notmatch '(?i)(unins\d*\.exe|uninstall|msiexec\.exe|setup\.exe)$') {
                return $cand
            }
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($InstallLocation)) {
        $dir = $InstallLocation.Trim('"').Trim()
        if (Test-Path -LiteralPath $dir -PathType Container) {
            try {
                $exes = @(Get-ChildItem -LiteralPath $dir -Filter "*.exe" -File -ErrorAction SilentlyContinue |
                    Where-Object { $_.Name -notmatch '(?i)^(unins|uninstall|crash|update|helper|setup)' } |
                    Sort-Object Length -Descending)
                if ($exes.Count -gt 0) {
                    return $exes[0].FullName
                }
            } catch { }
        }
    }
    return ""
}

function Get-InstalledAppsSnapshot {
    if (-not $Script:IsWindowsOs) { return @() }
    $regPaths = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*"
    )
    $seen = @{}
    $list = New-Object System.Collections.Generic.List[object]

    foreach ($rp in $regPaths) {
        $items = @()
        try { $items = @(Get-ItemProperty -Path $rp -ErrorAction SilentlyContinue 2>$null) } catch { $items = @() }
        foreach ($it in $items) {
            $name = Clean-HardwareString ([string](Get-PropValue $it "DisplayName" "")) ""
            if ([string]::IsNullOrWhiteSpace($name)) { continue }
            $sysComp = To-Int64 (Get-PropValue $it "SystemComponent" 0) 0
            if ($sysComp -eq 1) { continue }
            if ($name -match '^(KB\d{6,}|Security Update for|Update for Microsoft)') { continue }

            $ver  = Clean-HardwareString ([string](Get-PropValue $it "DisplayVersion" "")) "N/A"
            $pub  = Clean-HardwareString ([string](Get-PropValue $it "Publisher" "")) (U "Kh\u00F4ng r\u00F5")
            $loc  = Clean-HardwareString ([string](Get-PropValue $it "InstallLocation" "")) ""
            $icon = [string](Get-PropValue $it "DisplayIcon" "")
            $date = Clean-HardwareString ([string](Get-PropValue $it "InstallDate" "")) ""
            if ($date -match '^(\d{4})(\d{2})(\d{2})$') {
                $date = "$($Matches[3])/$($Matches[2])/$($Matches[1])"
            } elseif ([string]::IsNullOrWhiteSpace($date)) {
                $date = "N/A"
            }

            $dedup = "$($name.ToLowerInvariant())|$($ver.ToLowerInvariant())"
            if ($seen.ContainsKey($dedup)) { continue }
            $seen[$dedup] = $true

            $exePath = Resolve-ExeFromDisplayIcon -DisplayIcon $icon -InstallLocation $loc
            $sigInfo = Get-FileSignatureSummary -FilePath $exePath

            $authLabel = U "Ch\u01B0a x\u00E1c \u0111\u1ECBnh file .exe ch\u00EDnh"
            $tone      = "Default"
            if ($sigInfo.Exists) {
                $authLabel = $sigInfo.Label
                if ($sigInfo.IsValid) { $tone = "Good" }
                elseif ($sigInfo.IsTampered) { $tone = "Bad" }
                else { $tone = "Warn" }
            }

            $list.Add([ordered]@{
                Name            = $name
                Version         = $ver
                Publisher       = $pub
                InstallDate     = $date
                InstallLocation = $loc
                MainExe         = $exePath
                SignatureStatus = $sigInfo.Status
                SignatureLabel  = $authLabel
                IsTampered      = $sigInfo.IsTampered
                Tone            = $tone
            })
        }
    }

    return @($list | Sort-Object { $_.Name })
}

function Resolve-SlmgrStatusText {
    param([int]$Status)
    switch ($Status) {
        1 { return (U "\u0110\u00C3 K\u00CDCH HO\u1EA0T B\u1EA2N QUY\u1EC0N (Licensed)") }
        0 { return (U "CH\u01AFA K\u00CDCH HO\u1EA0T (Unlicensed)") }
        2 { return (U "Th\u1EDDi gian \u00E2n h\u1EA1n ban \u0111\u1EA7u (OOB Grace)") }
        3 { return (U "H\u1EBFt h\u1EA1n thay \u0111\u1ED5i ph\u1EA7n c\u1EE9ng (OOT Grace)") }
        4 { return (U "B\u1EA3n quy\u1EC1n kh\u00F4ng h\u1EE3p l\u1EC7 (Non-Genuine Grace)") }
        5 { return (U "CH\u01AFA B\u1EA2N QUY\u1EC0N / H\u1EBET H\u1EA0N (Notification Mode)") }
        6 { return (U "Gia h\u1EA1n m\u1EDF r\u1ED9ng (Extended Grace)") }
        default { return (U "Kh\u00F4ng x\u00E1c \u0111\u1ECBnh (M\u00E3: $Status)") }
    }
}

function Audit-WindowsLicenseInfo {
    $slpList = @(Get-SafeCim -ClassName "SoftwareLicensingProduct" -Filter "ApplicationID='55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL")
    $sls     = @(Get-SafeCim -ClassName "SoftwareLicensingService") | Select-Object -First 1

    $oa3Note = U "Kh\u00F4ng c\u00F3 kh\u00F3a OEM nh\u00FAng s\u1EB5n trong BIOS Mainboard (M\u00E1y l\u1EAFp r\u00E1p ho\u1EB7c b\u1EA3n Retail/Volume)"
    if ($null -ne $sls) {
        $oa3Key  = [string](Get-PropValue $sls "OA3xOriginalProductKey" "")
        $oa3Desc = Clean-HardwareString ([string](Get-PropValue $sls "OA3xOriginalProductKeyDescription" "")) ""
        if (-not [string]::IsNullOrWhiteSpace($oa3Key) -and $oa3Key.Length -ge 5) {
            $last5 = $oa3Key.Substring($oa3Key.Length - 5)
            $oa3Note = U "C\u00D3 KH\u00D3A B\u1EA2N QUY\u1EC0N OEM CH\u00CDNH H\u00C3NG NH\u00DANG TRONG BIOS (K\u1EBFt th\u00FAc: ...-$last5 | $oa3Desc)"
        }
    }

    if ($slpList.Count -eq 0) {
        return [ordered]@{
            ProductName = "Windows OS"
            StatusText  = U "Ch\u01B0a k\u00EDch ho\u1EA1t ho\u1EB7c d\u1ECBch v\u1EE5 Software Protection \u0111ang t\u1EAFt"
            Channel     = "Unknown"
            PartialKey  = "N/A"
            BiosOemKey  = $oa3Note
            Assessment  = U "C\u1EA6N KI\u1EC2M TRA L\u1EA0I: Kh\u00F4ng t\u00ECm th\u1EA5y gi\u1EA5y ph\u00E9p Windows \u0111ang ho\u1EA1t \u0111\u1ED9ng"
            Tone        = "Warn"
        }
    }

    $active = $slpList | Sort-Object { (To-Int64 (Get-PropValue $_ "LicenseStatus" 0) 0) -eq 1 } -Descending | Select-Object -First 1
    $pName  = Clean-HardwareString ([string](Get-PropValue $active "Name" "Windows"))
    $desc   = Clean-HardwareString ([string](Get-PropValue $active "Description" ""))
    $lStat  = [int](To-Int64 (Get-PropValue $active "LicenseStatus" 0) 0)
    $pKey   = Clean-HardwareString ([string](Get-PropValue $active "PartialProductKey" "N/A"))
    $graceMin = To-Int64 (Get-PropValue $active "GracePeriodRemaining" 0) 0
    $kmsHost  = Clean-HardwareString ([string](Get-PropValue $active "DiscoveredKeyManagementServiceMachineName" "")) ""
    if ([string]::IsNullOrWhiteSpace($kmsHost)) {
        $kmsHost = Clean-HardwareString ([string](Get-PropValue $active "KeyManagementServiceMachine" "")) ""
    }

    $channel = "Standard"
    if ($desc -match 'OEM_DM|OEM_SLP|OEM_COA') { $channel = U "OEM Ch\u00EDnh h\u00E3ng (G\u1EAFn theo Mainboard)" }
    elseif ($desc -match 'RETAIL')             { $channel = U "Retail (B\u1EA3n quy\u1EC1n th\u01B0\u01A1ng m\u1EA1i / Digital License v\u0129nh vi\u1EC5n)" }
    elseif ($desc -match 'VOLUME_MAK')         { $channel = U "Volume MAK (B\u1EA3n quy\u1EC1n Doanh nghi\u1EC7p v\u0129nh vi\u1EC5n)" }
    elseif ($desc -match 'VOLUME_KMSCLIENT')   { $channel = U "Volume KMS Client (K\u00EDch ho\u1EA1t \u0111\u1ECBnh k\u1EF3 180 ng\u00E0y qua m\u00E1y ch\u1EE7 KMS)" }
    else { $channel = $desc }

    $statText = Resolve-SlmgrStatusText $lStat
    $assess   = U "B\u1EA3n quy\u1EC1n Windows h\u1EE3p l\u1EC7, k\u00EDch ho\u1EA1t v\u0129nh vi\u1EC5n."
    $tone     = "Good"

    if ($lStat -ne 1) {
        $assess = U "Windows CH\u01AFA \u0110\u01AF\u1EE2C K\u00CDCH HO\u1EA0T b\u1EA3n quy\u1EC1n h\u1EE3p l\u1EC7."
        $tone   = "Warn"
    } elseif ($desc -match 'VOLUME_KMSCLIENT') {
        $daysLeft = [Math]::Round(($graceMin / 1440.0), 1)
        if ($kmsHost -match '(?i)(msguides|lotro|kms|127\.0\.0\.1|localhost|0\.0\.0\.0|autopico|kmspico)') {
            $assess = U ("C\u1EA2NH B\u00C1O: K\u00EDch ho\u1EA1t KMS kh\u00F4ng ch\u00EDnh th\u1EE9c (M\u00E1y ch\u1EE7 KMS: $kmsHost | C\u00F2n $daysLeft ng\u00E0y) \u2014 Kh\u00F4ng ph\u1EA3i b\u1EA3n quy\u1EC1n OEM/Retail v\u0129nh vi\u1EC5n!")
            $tone   = "Bad"
        } else {
            $kmsInfo = $kmsHost
            if ([string]::IsNullOrWhiteSpace($kmsInfo)) { $kmsInfo = "Auto/DNS" }
            $assess = U ("\u0110ang k\u00EDch ho\u1EA1t d\u1EA1ng KMS 180 ng\u00E0y (KMS Host: $kmsInfo | C\u00F2n l\u1EA1i: $daysLeft ng\u00E0y). \u0110\u1ED1i chi\u1EBFu xem \u0111\u01A1n v\u1ECB c\u00F3 KMS Server n\u1ED9i b\u1ED9 hay d\u00F9ng tool KMS.")
            $tone   = "Warn"
        }
    }

    return [ordered]@{
        ProductName = $pName
        StatusText  = $statText
        Channel     = $channel
        PartialKey  = "XXXXX-XXXXX-XXXXX-XXXXX-$pKey"
        BiosOemKey  = $oa3Note
        Assessment  = $assess
        Tone        = $tone
    }
}

function Audit-OfficeLicenseInfo {
    param([array]$InstalledApps)

    $officeLic = @(Get-SafeCim -ClassName "SoftwareLicensingProduct" -Filter "ApplicationID='0ff1ce15-a989-479d-af46-f275c6370663' AND PartialProductKey IS NOT NULL")
    if ($officeLic.Count -eq 0) {
        $officeLic = @(Get-SafeCim -ClassName "OfficeSoftwareProtectionProduct" -Filter "PartialProductKey IS NOT NULL")
    }

    $c2rRelease = ""
    $c2rVer     = ""
    $ohookFound = $false
    $ohookPath  = ""

    if ($Script:IsWindowsOs) {
        try {
            $c2r = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" -ErrorAction SilentlyContinue
            if ($null -ne $c2r) {
                $c2rRelease = [string](Get-PropValue $c2r "ProductReleaseIds" "")
                $c2rVer     = [string](Get-PropValue $c2r "VersionToReport" "")
            }
        } catch { }

        # Detect Ohook crack (sppc64.dll / sppc32.dll symlink/hook alongside sppcs.dll in Office vfs\System)
        $vfsDirs = @(
            "$env:ProgramFiles\Microsoft Office\root\vfs\System",
            "${env:ProgramFiles(x86)}\Microsoft Office\root\vfs\System"
        )
        foreach ($vd in $vfsDirs) {
            if ([string]::IsNullOrWhiteSpace($vd)) { continue }
            foreach ($dllName in @("sppc64.dll", "sppc32.dll", "sppc.dll")) {
                $cand = Join-Path $vd $dllName
                if (Test-Path -LiteralPath $cand -PathType Leaf) {
                    $sig = Get-FileSignatureSummary -FilePath $cand
                    if (-not $sig.IsValid) {
                        $ohookFound = $true
                        $ohookPath  = $cand
                    }
                }
            }
        }
    }

    if ($officeLic.Count -eq 0 -and [string]::IsNullOrWhiteSpace($c2rRelease)) {
        $anyOfficeApp = @($InstalledApps | Where-Object { $_.Name -match '(?i)(Microsoft Office|Microsoft 365|WPS Office|LibreOffice)' })
        if ($anyOfficeApp.Count -gt 0) {
            $names = ($anyOfficeApp | ForEach-Object { "$($_.Name) ($($_.Version))" }) -join "; "
            return [ordered]@{
                Installed  = $true
                SuiteName  = $names
                StatusText = U "\u0110\u00E3 c\u00E0i \u0111\u1EB7t nh\u01B0ng kh\u00F4ng d\u00F9ng gi\u1EA5y ph\u00E9p OSPP truy\u1EC1n th\u1ED1ng (Microsoft Store / Microsoft 365 OAuth / B\u1ED9 Office thay th\u1EBF)"
                Detail     = U "Ki\u1EC3m tra t\u00E0i kho\u1EA3n \u0111\u0103ng nh\u1EADp tr\u1EF1c ti\u1EBFp trong \u1EE9ng d\u1EE5ng Word/Excel."
                Tone       = "Accent"
            }
        }
        return [ordered]@{
            Installed  = $false
            SuiteName  = U "Ch\u01B0a c\u00E0i \u0111\u1EB7t Microsoft Office"
            StatusText = U "Kh\u00F4ng ph\u00E1t hi\u1EC7n b\u1ED9 Microsoft Office tr\u00EAn m\u00E1y"
            Detail     = "N/A"
            Tone       = "Muted"
        }
    }

    $entries = New-Object System.Collections.Generic.List[string]
    $overallTone = "Good"
    foreach ($ol in $officeLic) {
        $nm   = Clean-HardwareString ([string](Get-PropValue $ol "Name" "Office"))
        $dsc  = Clean-HardwareString ([string](Get-PropValue $ol "Description" ""))
        $st   = [int](To-Int64 (Get-PropValue $ol "LicenseStatus" 0) 0)
        $pk   = Clean-HardwareString ([string](Get-PropValue $ol "PartialProductKey" "N/A"))
        $gr   = To-Int64 (Get-PropValue $ol "GracePeriodRemaining" 0) 0
        $stLb = Resolve-SlmgrStatusText $st

        $note = ""
        if ($dsc -match 'KMS') {
            $days = [Math]::Round(($gr / 1440.0), 1)
            $note = U " [C\u1EA2NH B\u00C1O: K\u00EDch ho\u1EA1t qua KMS 180 ng\u00E0y - c\u00F2n $days ng\u00E0y, ph\u1ED5 bi\u1EBFn \u1EDF tool KMS]"
            if ($overallTone -ne "Bad") { $overallTone = "Warn" }
        } elseif ($st -ne 1) {
            $overallTone = "Warn"
        }
        $entries.Add("$nm | Key: ...-$pk | $stLb ($dsc)$note")
    }

    if ($ohookFound) {
        $overallTone = "Bad"
        $entries.Add((U "PH\u00C1T HI\u1EC6N CAN THI\u1EC6P CRACK OHOOK: T\u1EC7p '$ohookPath' kh\u00F4ng c\u00F3 ch\u1EEF k\u00FD s\u1ED1 Microsoft (hook gi\u1EA3 m\u1EA1o b\u1EA3n quy\u1EC1n Office)!"))
    }

    $suiteTitle = "Microsoft Office"
    if (-not [string]::IsNullOrWhiteSpace($c2rRelease)) {
        $suiteTitle = "Microsoft Office ($c2rRelease - Build $c2rVer)"
    }

    return [ordered]@{
        Installed  = $true
        SuiteName  = $suiteTitle
        StatusText = ($entries -join "`n")
        Detail     = U "T\u1ED5ng s\u1ED1 gi\u1EA5y ph\u00E9p Office ghi nh\u1EADn: $($officeLic.Count)"
        Tone       = $overallTone
    }
}

function Audit-SpecializedSoftware {
    param([array]$InstalledApps, [array]$BlockedHosts)

    $results = New-Object System.Collections.Generic.List[object]

    # 1. AutoCAD / Autodesk
    $acadApps = @($InstalledApps | Where-Object { $_.Name -match '(?i)\b(AutoCAD|Autodesk Civil 3D|Autodesk Revit|3ds Max|Inventor)\b' -and $_.Name -notmatch '(?i)(Material Library|Genuine Service|Desktop App|Access|Save to Web|Licensing Service)' })
    if ($acadApps.Count -eq 0) {
        $results.Add([ordered]@{
            Software = "AutoCAD / Autodesk"
            Status   = U "Ch\u01B0a c\u00E0i \u0111\u1EB7t tr\u00EAn m\u00E1y"
            Detail   = U "Kh\u00F4ng ghi nh\u1EADn ph\u1EA7n m\u1EC1m AutoCAD / Autodesk trong h\u1EC7 th\u1ED1ng."
            Tone     = "Muted"
        })
    } else {
        $acadLines = New-Object System.Collections.Generic.List[string]
        $acadTone  = "Good"
        $flexEnv   = ""
        if ($Script:IsWindowsOs) { $flexEnv = [string]$env:ADSKFLEX_LICENSE_FILE }
        $adskHosts = @($BlockedHosts | Where-Object { $_ -match 'autodesk\.com' })

        foreach ($ap in $acadApps) {
            $line = "$($ap.Name) (Ver: $($ap.Version)) | $($ap.SignatureLabel)"
            if ($ap.IsTampered) {
                $acadTone = "Bad"
                $line += U " -> C\u1EA2NH B\u00C1O: File th\u1EF1c thi b\u1ECB s\u1EEDa \u0111\u1ED5i ch\u1EEF k\u00FD s\u1ED1 (Nghi v\u1EA5n Patch/Crack)!"
            }
            if (-not [string]::IsNullOrWhiteSpace($ap.InstallLocation) -and (Test-Path -LiteralPath $ap.InstallLocation)) {
                $suspectDlls = @("netapi32.dll", "version.dll", "adskflex.exe", "xf-adsk.exe")
                foreach ($sd in $suspectDlls) {
                    $p = Join-Path $ap.InstallLocation $sd
                    if (Test-Path -LiteralPath $p -PathType Leaf) {
                        $s = Get-FileSignatureSummary -FilePath $p
                        if (-not $s.IsValid) {
                            $acadTone = "Bad"
                            $line += U ("`n   [!] Ph\u00E1t hi\u1EC7n file can thi\u1EC7p kh\u00F4ng ch\u1EEF k\u00FD Autodesk trong th\u01B0 m\u1EE5c c\u00E0i: $p")
                        }
                    }
                }
            }
            $acadLines.Add($line)
        }
        if (-not [string]::IsNullOrWhiteSpace($flexEnv)) {
            $acadLines.Add((U "Gi\u1EA5y ph\u00E9p m\u1EA1ng (ADSKFLEX_LICENSE_FILE): $flexEnv"))
        }
        if ($adskHosts.Count -gt 0) {
            $acadTone = "Bad"
            $acadLines.Add((U ("C\u1EA2NH B\u00C1O: File hosts \u0111ang ch\u1EB7n m\u00E1y ch\u1EE7 b\u1EA3n quy\u1EC1n Autodesk (" + ($adskHosts -join ", ") + ")!")))
        }
        $statSummary = U "\u0110\u00E3 c\u00E0i \u0111\u1EB7t ($($acadApps.Count) phi\u00EAn b\u1EA3n) \u2014 Ch\u1EEF k\u00FD g\u1ED1c h\u1EE3p l\u1EC7 (Ki\u1EC3m tra Autodesk ID / License Server)"
        if ($acadTone -eq "Bad") { $statSummary = U "NGHI V\u1EA4N CRACK / CAN THI\u1EC6P B\u1EA2N QUY\u1EC0N AUTODESK" }
        $results.Add([ordered]@{
            Software = "AutoCAD / Autodesk"
            Status   = $statSummary
            Detail   = ($acadLines -join "`n")
            Tone     = $acadTone
        })
    }

    # 2. WinRAR
    $rarApps = @($InstalledApps | Where-Object { $_.Name -match '(?i)\bWinRAR\b' })
    $rarDir  = ""
    if ($rarApps.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($rarApps[0].InstallLocation)) {
        $rarDir = $rarApps[0].InstallLocation
    }
    if ([string]::IsNullOrWhiteSpace($rarDir) -and $Script:IsWindowsOs) {
        foreach ($candDir in @("$env:ProgramFiles\WinRAR", "${env:ProgramFiles(x86)}\WinRAR")) {
            if (-not [string]::IsNullOrWhiteSpace($candDir) -and (Test-Path -LiteralPath (Join-Path $candDir "WinRAR.exe"))) {
                $rarDir = $candDir
                break
            }
        }
    }
    if ([string]::IsNullOrWhiteSpace($rarDir) -and $rarApps.Count -eq 0) {
        $results.Add([ordered]@{
            Software = "WinRAR"
            Status   = U "Ch\u01B0a c\u00E0i \u0111\u1EB7t tr\u00EAn m\u00E1y"
            Detail   = U "Kh\u00F4ng ghi nh\u1EADn ph\u1EA7n m\u1EC1m WinRAR."
            Tone     = "Muted"
        })
    } else {
        $rarExe = ""
        if (-not [string]::IsNullOrWhiteSpace($rarDir)) { $rarExe = Join-Path $rarDir "WinRAR.exe" }
        $rarSig = Get-FileSignatureSummary -FilePath $rarExe
        $keyPaths = New-Object System.Collections.Generic.List[string]
        if (-not [string]::IsNullOrWhiteSpace($rarDir)) { $keyPaths.Add((Join-Path $rarDir "rarreg.key")) }
        if ($Script:IsWindowsOs -and -not [string]::IsNullOrWhiteSpace($env:APPDATA)) {
            $keyPaths.Add((Join-Path $env:APPDATA "WinRAR\rarreg.key"))
        }
        $foundKeyFile = ""
        foreach ($kp in $keyPaths) {
            if (Test-Path -LiteralPath $kp -PathType Leaf) { $foundKeyFile = $kp; break }
        }

        if ($rarSig.IsTampered) {
            $results.Add([ordered]@{
                Software = "WinRAR"
                Status   = U "C\u1EA2NH B\u00C1O: WinRAR.exe \u0110\u00C3 B\u1ECA PATCH/S\u1EECA \u0110\u1ED4I (M\u1EA5t ch\u1EEF k\u00FD s\u1ED1 win.rar GmbH)"
                Detail   = "$rarExe | $($rarSig.Label)"
                Tone     = "Bad"
            })
        } elseif ([string]::IsNullOrWhiteSpace($foundKeyFile)) {
            $results.Add([ordered]@{
                Software = "WinRAR"
                Status   = U "B\u1EA3n D\u00F9ng th\u1EED / \u0110\u00E1nh gi\u00E1 (Trial / Evaluation \u2014 Ch\u01B0a c\u00F3 kh\u00F3a rarreg.key)"
                Detail   = U "B\u1ED9 c\u00E0i nguy\u00EAn g\u1ED1c ($($rarSig.Label)), ch\u01B0a n\u1EA1p file b\u1EA3n quy\u1EC1n th\u01B0\u01A1ng m\u1EA1i rarreg.key."
                Tone     = "Warn"
            })
        } else {
            $owner = "Unknown"
            $tier  = "License"
            try {
                $kLines = @(Get-Content -LiteralPath $foundKeyFile -TotalCount 6 -ErrorAction Stop)
                if ($kLines.Count -ge 3) {
                    $owner = $kLines[1].Trim()
                    $tier  = $kLines[2].Trim()
                }
            } catch { }
            $rTone = "Good"
            $rStat = U "\u0110\u00E3 n\u1EA1p kh\u00F3a \u0111\u0103ng k\u00FD (Registered to: $owner)"
            if ($owner -match '(?i)(Pirate|Crack|Keygen|Warez| Team|Admin@|pcsoft|igetintopc|taiwebs)') {
                $rTone = "Bad"
                $rStat = U "NGHI V\u1EA4N KH\u00D3A RARREG.KEY CHIA S\u1EBA L\u1EACU ($owner)"
            } elseif ($tier -match '(?i)Unlimited Company License') {
                $rTone = "Warn"
                $rStat = U "C\u00F3 kh\u00F3a rarreg.key ($owner - $tier) -> C\u1EA7n \u0111\u1ED1i chi\u1EBFu ch\u1EE9ng t\u1EEB mua b\u1EA3n quy\u1EC1n \u0111\u01A1n v\u1ECB"
            }
            $results.Add([ordered]@{
                Software = "WinRAR"
                Status   = $rStat
                Detail   = U "T\u1EC7p kh\u00F3a: $foundKeyFile | Lo\u1EA1i: $tier | Th\u1EF1c thi: $($rarSig.Label)"
                Tone     = $rTone
            })
        }
    }

    # 3. Adobe Suite
    $adobeApps = @($InstalledApps | Where-Object { $_.Name -match '(?i)\bAdobe\b' -and $_.Name -notmatch '(?i)(Refresh Manager|Genuine Service)' })
    if ($adobeApps.Count -eq 0) {
        $results.Add([ordered]@{
            Software = "Adobe (Acrobat / Creative Cloud)"
            Status   = U "Ch\u01B0a c\u00E0i \u0111\u1EB7t tr\u00EAn m\u00E1y"
            Detail   = U "Kh\u00F4ng ghi nh\u1EADn ph\u1EA7n m\u1EC1m Adobe."
            Tone     = "Muted"
        })
    } else {
        $adobeTone  = "Good"
        $adobeNotes = New-Object System.Collections.Generic.List[string]
        $adobeHosts = @($BlockedHosts | Where-Object { $_ -match '(adobe\.io|adobe\.com|adobestats\.io)' })

        foreach ($ad in $adobeApps) {
            $isReader = ($ad.Name -match '(?i)Acrobat Reader')
            $tag = U "Th\u01B0\u01A1ng m\u1EA1i / B\u1EA3n quy\u1EC1n"
            if ($isReader) { $tag = U "B\u1EA3n \u0111\u1ECDc PDF Mi\u1EC5n ph\u00ED (Freeware)" }
            $line = "$($ad.Name) ($($ad.Version)) [$tag] | $($ad.SignatureLabel)"
            if ($ad.IsTampered) {
                $adobeTone = "Bad"
                $line += U " -> C\u1EA2NH B\u00C1O: File th\u1EF1c thi b\u1ECB patch m\u1EA5t ch\u1EEF k\u00FD Adobe!"
            }
            if (-not [string]::IsNullOrWhiteSpace($ad.InstallLocation) -and (Test-Path -LiteralPath $ad.InstallLocation)) {
                foreach ($dll in @("amtlib.dll", "Registration.dll", "Acrobat.dll")) {
                    $dp = Join-Path $ad.InstallLocation $dll
                    if (Test-Path -LiteralPath $dp -PathType Leaf) {
                        $ds = Get-FileSignatureSummary -FilePath $dp
                        if ($ds.IsTampered -or ($ds.Status -eq "NotSigned")) {
                            $adobeTone = "Bad"
                            $line += U ("`n   [!] T\u1EC7p '$dp' m\u1EA5t ch\u1EEF k\u00FD s\u1ED1 Adobe Inc. (D\u1EA5u hi\u1EC7u Patch GenP / amtemu)!")
                        }
                    }
                }
            }
            $adobeNotes.Add($line)
        }

        if ($adobeHosts.Count -gt 0) {
            $adobeTone = "Bad"
            $sampleHosts = (@($adobeHosts | Select-Object -First 3) -join ", ")
            $adobeNotes.Add((U ("C\u1EA2NH B\u00C1O: File hosts \u0111ang ch\u1EB7n " + $adobeHosts.Count + " t\u00EAn mi\u1EC1n ki\u1EC3m tra b\u1EA3n quy\u1EC1n Adobe (VD: " + $sampleHosts + ")!")))
        }

        $adSummary = U "\u0110\u00E3 c\u00E0i \u0111\u1EB7t ($($adobeApps.Count) \u1EE9ng d\u1EE5ng Adobe) \u2014 Ch\u1EEF k\u00FD s\u1ED1 nguy\u00EAn v\u1EB9n"
        if ($adobeTone -eq "Bad") { $adSummary = U "PH\u00C1T HI\u1EC6N D\u1EA4U HI\u1EC6U PATCH CRACK / CH\u1EB6N HOSTS B\u1EA2N QUY\u1EC0N ADOBE" }
        $results.Add([ordered]@{
            Software = "Adobe (Acrobat / Creative Cloud)"
            Status   = $adSummary
            Detail   = ($adobeNotes -join "`n")
            Tone     = $adobeTone
        })
    }

    # 4. IDM (Internet Download Manager)
    $idmApps = @($InstalledApps | Where-Object { $_.Name -match '(?i)Internet Download Manager' })
    $idmExe  = ""
    $idmReg  = $null
    if ($Script:IsWindowsOs) {
        try { $idmReg = Get-ItemProperty -Path "HKCU:\Software\DownloadManager" -ErrorAction SilentlyContinue } catch { }
        if ($null -eq $idmReg) {
            try { $idmReg = Get-ItemProperty -Path "HKLM:\SOFTWARE\WOW6432Node\DownloadManager" -ErrorAction SilentlyContinue } catch { }
        }
        if ($null -ne $idmReg) {
            $idmExe = [string](Get-PropValue $idmReg "ExePath" "")
        }
        if ([string]::IsNullOrWhiteSpace($idmExe)) {
            foreach ($p in @("${env:ProgramFiles(x86)}\Internet Download Manager\IDMan.exe", "$env:ProgramFiles\Internet Download Manager\IDMan.exe")) {
                if (-not [string]::IsNullOrWhiteSpace($p) -and (Test-Path -LiteralPath $p)) { $idmExe = $p; break }
            }
        }
    }

    if ($idmApps.Count -eq 0 -and [string]::IsNullOrWhiteSpace($idmExe)) {
        $results.Add([ordered]@{
            Software = "IDM (Internet Download Manager)"
            Status   = U "Ch\u01B0a c\u00E0i \u0111\u1EB7t tr\u00EAn m\u00E1y"
            Detail   = U "Kh\u00F4ng ghi nh\u1EADn ph\u1EA7n m\u1EC1m IDM."
            Tone     = "Muted"
        })
    } else {
        $idmSig   = Get-FileSignatureSummary -FilePath $idmExe
        $fn       = Clean-HardwareString ([string](Get-PropValue $idmReg "FName" "")) ""
        $ln       = Clean-HardwareString ([string](Get-PropValue $idmReg "LName" "")) ""
        $em       = Clean-HardwareString ([string](Get-PropValue $idmReg "Email" "")) ""
        $ser      = [string](Get-PropValue $idmReg "Serial" "")
        $idmHosts = @($BlockedHosts | Where-Object { $_ -match '(tonec\.com|internetdownloadmanager\.com|registeridm\.com)' })

        $idmTone  = "Good"
        $idmStat  = ""
        $maskedSer = U "Ch\u01B0a nh\u1EADp Serial (D\u00F9ng th\u1EED 30 ng\u00E0y)"
        if (-not [string]::IsNullOrWhiteSpace($ser)) {
            $tail = $ser
            if ($ser.Length -gt 5) { $tail = "...-" + $ser.Substring($ser.Length - 5) }
            $maskedSer = "Serial: $tail"
        }

        if ($idmSig.IsTampered) {
            $idmTone = "Bad"
            $idmStat = U "PH\u00C1T HI\u1EC6N PATCH CRACK IDMan.exe (M\u1EA5t ch\u1EEF k\u00FD s\u1ED1 Tonec Inc.)"
        } elseif ($idmHosts.Count -gt 0) {
            $idmTone = "Bad"
            $idmStat = U "PH\u00C1T HI\u1EC6N CH\u1EB6N M\u00C1Y CH\u1EE6 K\u00CDCH HO\u1EA0T IDM TRONG FILE HOSTS"
        } elseif ([string]::IsNullOrWhiteSpace($ser)) {
            $idmTone = "Warn"
            $idmStat = U "\u0110ang \u1EDF ch\u1EBF \u0111\u1ED9 D\u00F9ng th\u1EED (Trial \u2014 Ch\u01B0a \u0111\u0103ng k\u00FD Serial b\u1EA3n quy\u1EC1n)"
        } else {
            $regUser = ("$fn $ln").Trim()
            $idmStat = U "\u0110\u00E3 \u0111\u0103ng k\u00FD Serial ($regUser | Email: $em)"
        }

        $idmDetail = U "T\u1EC7p ch\u00EDnh: $idmExe | $($idmSig.Label) | $maskedSer"
        if ($idmHosts.Count -gt 0) {
            $idmDetail += U ("`nCh\u1EB7n Hosts: " + ($idmHosts -join ", "))
        }
        $results.Add([ordered]@{
            Software = "IDM (Internet Download Manager)"
            Status   = $idmStat
            Detail   = $idmDetail
            Tone     = $idmTone
        })
    }

    return $results.ToArray()
}

function Collect-LicenseAuditBundle {
    param([AllowNull()][System.Collections.IDictionary]$Mock = $null)
    if ($null -ne $Mock -and $Mock.Contains("Licenses")) { return $Mock["Licenses"] }

    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        $apps    = @(Get-InstalledAppsSnapshot)
        $blocked = @(Get-HostsBlockedDomains)
        $winLic  = Audit-WindowsLicenseInfo
        $offLic  = Audit-OfficeLicenseInfo -InstalledApps $apps
        $specLic = @(Audit-SpecializedSoftware -InstalledApps $apps -BlockedHosts $blocked)

        $signedCount   = @($apps | Where-Object { $_.SignatureStatus -eq "Valid" }).Count
        $tamperedCount = @($apps | Where-Object { $_.IsTampered }).Count
        $unsignedCount = @($apps | Where-Object { $_.SignatureStatus -eq "NotSigned" }).Count

        return [ordered]@{
            WindowsLicense      = $winLic
            OfficeLicense       = $offLic
            SpecializedSoftware = $specLic
            InstalledApps       = $apps
            TotalAppsCount      = $apps.Count
            SignedAppsCount     = $signedCount
            UnsignedAppsCount   = $unsignedCount
            TamperedAppsCount   = $tamperedCount
            BlockedHosts        = $blocked
        }
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

function Show-LicenseAuditReport {
    $Script:AuditCache.CollectedAt = Get-Date
    $Script:AuditCache.Licenses = Collect-LicenseAuditBundle
    $lic = $Script:AuditCache.Licenses
    $w   = $lic.WindowsLicense
    $o   = $lic.OfficeLicense

    Write-SectionHeader -Title (U "KI\u1EC2M TO\u00C1N B\u1EA2N QUY\u1EC0N WINDOWS, OFFICE & PH\u1EA6N M\u1EC0M CHUY\u00CAN D\u1EE4NG") `
        -Subtitle (U "\u0110\u1ED1i chi\u1EBFu WMI SoftwareLicensing, Kh\u00F3a OEM BIOS, Ch\u1EEF k\u00FD s\u1ED1 Authenticode & D\u1EA5u v\u1EBFt KMS/Crack/Hosts")

    Write-KeyValueTable -Rows @(
        (New-KvRow (U "H\u1EC7 \u0111i\u1EC1u h\u00E0nh Windows") $w.ProductName "Accent")
        (New-KvRow (U "Tr\u1EA1ng th\u00E1i K\u00EDch ho\u1EA1t Windows") $w.StatusText $w.Tone)
        (New-KvRow (U "K\u00EAnh B\u1EA3n quy\u1EC1n & M\u00E3 Key") "$($w.Channel)  |  Key: $($w.PartialKey)")
        (New-KvRow (U "Kh\u00F3a B\u1EA3n quy\u1EC1n OEM trong BIOS") $w.BiosOemKey "Accent")
        (New-KvRow (U "K\u1EBFt lu\u1EADn B\u1EA3n quy\u1EC1n Windows") $w.Assessment $w.Tone)
        (New-KvRow (U "B\u1ED9 Microsoft Office") "$($o.SuiteName)`n$($o.StatusText)" $o.Tone)
    )

    Write-SectionHeader -Title (U "KI\u1EC2M TRA B\u1EA2N QUY\u1EC0N AUTOCAD, WINRAR, ADOBE & IDM")
    $spRows = New-Object System.Collections.Generic.List[object]
    foreach ($sp in $lic.SpecializedSoftware) {
        $spRows.Add((New-KvRow $sp.Software "$($sp.Status)`n$($sp.Detail)" $sp.Tone))
    }
    Write-KeyValueTable -Rows $spRows.ToArray()

    Write-SectionHeader -Title (U "DANH S\u00C1CH TO\u00C0N B\u1ED8 PH\u1EA6N M\u1EC0M \u0110ANG C\u00D3 TRONG M\u00C1Y ($($lic.TotalAppsCount) PH\u1EA6N M\u1EC0M)") `
        -Subtitle (U "Ch\u1EEF k\u00FD s\u1ED1 H\u1EE3p l\u1EC7: $($lic.SignedAppsCount) | Kh\u00F4ng ch\u1EEF k\u00FD: $($lic.UnsignedAppsCount) | Ch\u1EEF k\u00FD l\u1ED7i/B\u1ECB s\u1EEDa \u0111\u1ED5i: $($lic.TamperedAppsCount)")

    $appRows = New-Object System.Collections.Generic.List[object]
    $aIdx = 0
    foreach ($ap in $lic.InstalledApps) {
        $aIdx++
        $info = U ("Phi\u00EAn b\u1EA3n: {0} | H\u00E3ng: {1} | Ng\u00E0y c\u00E0i: {2}`nKi\u1EC3m tra ch\u1EEF k\u00FD th\u1EF1c thi: {3}" -f `
            $ap.Version, $ap.Publisher, $ap.InstallDate, $ap.SignatureLabel)
        if ($ap.IsTampered -and -not [string]::IsNullOrWhiteSpace($ap.MainExe)) {
            $info += U "`n[!] \u0110\u01B0\u1EDDng d\u1EABn file nghi v\u1EA5n b\u1ECB can thi\u1EC7p: $($ap.MainExe)"
        }
        $appRows.Add((New-KvRow ("#{0}. {1}" -f $aIdx, $ap.Name) $info $ap.Tone))
    }
    if ($appRows.Count -eq 0) {
        $appRows.Add((New-KvRow (U "Danh s\u00E1ch ph\u1EA7n m\u1EC1m") (U "Kh\u00F4ng \u0111\u1ECDc \u0111\u01B0\u1EE3c danh s\u00E1ch ho\u1EB7c m\u00F4i tr\u01B0\u1EDDng phi Windows") "Muted"))
    }
    Write-KeyValueTable -Rows $appRows.ToArray()
}

# ---------------------------------------------------------------------------
# 9. HIGHEST-PRIVILEGE SECURITY, VIRUS & HACK-TOOL SCANNER (NON-DESTRUCTIVE)
# ---------------------------------------------------------------------------
function Get-SafeSha256 {
    param([string]$FilePath)
    if ([string]::IsNullOrWhiteSpace($FilePath) -or (-not (Test-Path -LiteralPath $FilePath -PathType Leaf -ErrorAction SilentlyContinue))) {
        return "N/A"
    }
    try {
        if (Get-Command Get-FileHash -ErrorAction SilentlyContinue) {
            $h = Get-FileHash -LiteralPath $FilePath -Algorithm SHA256 -ErrorAction SilentlyContinue 2>$null
            if ($null -ne $h -and -not [string]::IsNullOrWhiteSpace($h.Hash)) {
                return $h.Hash.ToUpperInvariant()
            }
        }
        $sha = [System.Security.Cryptography.SHA256]::Create()
        $fs  = [System.IO.File]::OpenRead($FilePath)
        try {
            $bytes = $sha.ComputeHash($fs)
            return ([BitConverter]::ToString($bytes) -replace '-', '')
        } finally {
            $fs.Dispose()
            $sha.Dispose()
        }
    } catch {
        return (U "\u0110ang b\u1ECB kh\u00F3a b\u1EDFi ti\u1EBFn tr\u00ECnh (File in use)")
    }
}

function New-SecurityFinding {
    param(
        [ValidateSet("CAO", "TRUNG BINH", "CANH BAO")][string]$Severity,
        [string]$Category,
        [string]$TargetPath,
        [string]$Reason,
        [string]$Sha256 = "N/A",
        [string]$SignatureInfo = "N/A",
        [int]$ProcessId = 0,
        [string]$CmdCleanup = "",
        [string]$PsCleanup = ""
    )

    $explorerCmd = ""
    if (-not [string]::IsNullOrWhiteSpace($TargetPath) -and $TargetPath -notmatch '^\[') {
        $explorerCmd = "explorer.exe /select,`"$TargetPath`""
    }

    if ([string]::IsNullOrWhiteSpace($CmdCleanup) -and (-not [string]::IsNullOrWhiteSpace($TargetPath)) -and $TargetPath -notmatch '^\[') {
        $killPart = ""
        if ($ProcessId -gt 0) {
            $killPart = "taskkill /F /PID $ProcessId & "
        }
        $parentDir = Split-Path -Parent $TargetPath
        $CmdCleanup = "${killPart}attrib -s -h -r `"$TargetPath`" & del /f /q `"$TargetPath`" & `"%ProgramFiles%\Windows Defender\MpCmdRun.exe`" -Scan -ScanType 3 -File `"$parentDir`""
    }

    if ([string]::IsNullOrWhiteSpace($PsCleanup) -and (-not [string]::IsNullOrWhiteSpace($TargetPath)) -and $TargetPath -notmatch '^\[') {
        $psKill = ""
        if ($ProcessId -gt 0) {
            $psKill = "Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue; "
        }
        $escapedSingle = $TargetPath -replace "'", "''"
        $PsCleanup = "${psKill}Remove-Item -LiteralPath '$escapedSingle' -Force -ErrorAction Stop"
    }

    return [ordered]@{
        Severity      = $Severity
        Category      = $Category
        TargetPath    = $TargetPath
        ExplorerJump  = $explorerCmd
        Reason        = $Reason
        Sha256        = $Sha256
        SignatureInfo = $SignatureInfo
        ProcessId     = $ProcessId
        CmdCleanup    = $CmdCleanup
        PsCleanup     = $PsCleanup
    }
}

function Test-SuspiciousFileCandidate {
    param([System.IO.FileInfo]$FileObj)
    if ($null -eq $FileObj) { return $null }

    $name     = $FileObj.Name
    $fullPath = $FileObj.FullName

    # 1. Social-engineering double extension executable traps (e.g. HopDong.pdf.exe, BangGia.xlsx.scr)
    if ($name -match '(?i)\.(pdf|doc|docx|xls|xlsx|ppt|pptx|jpg|jpeg|png|txt|mp4|zip|rar)\.(exe|scr|bat|cmd|vbs|hta|js|com|pif)$') {
        return @{
            Severity = "CAO"
            Category = U "M\u00E3 \u0111\u1ED9c Gi\u1EA3 m\u1EA1o \u0110u\u00F4i t\u1EC7p T\u00E0i li\u1EC7u (Double-Extension Malware)"
            Reason   = U ("T\u1EC7p th\u1EF1c thi ng\u1EE5y trang d\u01B0\u1EDBi d\u1EA1ng t\u00E0i li\u1EC7u/h\u00ECnh \u1EA3nh ('$name') \u2014 d\u1EA5u hi\u1EC7u \u0111i\u1EC3n h\u00ECnh c\u1EE7a Virus/Trojan l\u1EEBa ng\u01B0\u1EDDi d\u00F9ng m\u1EDF file.")
        }
    }

    # 2. Known RAT / CoinMiner / Credential Dumper / Pentest Backdoor filenames
    if ($name -match '(?i)(^|[\W_])(mimikatz|lazagne|xmrig|nbminer|phoenixminer|t-rex\.exe|gminer|lolminer|njrat|asyncrat|quasarrat|darkcomet|remcos|nanocore|cobaltstrike|meterpreter|nc64|netcat|chisel|ligolo|sharpview|rubeus|bloodhound|sharphound)([\W_]|$)') {
        $matchToken = $Matches[2]
        return @{
            Severity = "CAO"
            Category = U "Ph\u1EA7n t\u1EED Virus / RAT / \u0110\u00E0o coin / C\u00F4ng c\u1EE5 T\u1EA5n c\u00F4ng (HackTool)"
            Reason   = U ("T\u00EAn t\u1EC7p tr\u00F9ng kh\u1EDBp m\u1EABu c\u00F4ng c\u1EE5 t\u1EA5n c\u00F4ng / m\u00E3 \u0111\u1ED9c \u0111\u00E0o coin / \u0111i\u1EC1u khi\u1EC3n t\u1EEB xa ('$matchToken').")
        }
    }

    # 3. Known KMS Activator / Crack / Patcher / Keygen / Trial Reset tools
    if ($name -match '(?i)(^|[\W_])(kmspico|autopico|secoh-qad|kmsauto|kms_vl_all|heu_kms|aact_x64|aact\.exe|w10digital|idm_trial_reset|idm\.trial\.reset|adobe[\._\-]?genp|genp[\-\._]\d|amtemu|xf-adsk|x-force|keygen|crack|patcher|activator|loader_by|ratiborus)([\W_]|$)') {
        $matchToken = $Matches[2]
        return @{
            Severity = "TRUNG BINH"
            Category = U "C\u00F4ng c\u1EE5 B\u1EBB kh\u00F3a / Crack / KMS Activator ti\u1EC1m \u1EA9n r\u1EE7i ro"
            Reason   = U ("Ph\u00E1t hi\u1EC7n c\u00F4ng c\u1EE5 k\u00EDch ho\u1EA1t l\u1EADu / b\u1EBB kh\u00F3a ph\u1EA7n m\u1EC1m ('$matchToken') \u2014 ngu\u1ED3n l\u00E2y nhi\u1EC5m Trojan/Backdoor ph\u1ED5 bi\u1EBFn nh\u1EA5t.")
        }
    }

    # 4. USB Autorun worm descriptor or executable hidden in Recycle Bin
    if ($name -match '(?i)^autorun\.inf$') {
        try {
            $rawContent = Get-Content -LiteralPath $fullPath -TotalCount 20 -ErrorAction SilentlyContinue
            $joined = ($rawContent -join "`n")
            if ($joined -match '(?i)(open|shellexecute)\s*=.*\.(exe|vbs|bat|cmd|scr|pif|com)') {
                return @{
                    Severity = "CAO"
                    Category = U "Virus L\u00E2y qua USB (Autorun Worm)"
                    Reason   = U "T\u1EC7p autorun.inf t\u1EF1 \u0111\u1ED9ng k\u00EDch ho\u1EA1t m\u00E3 th\u1EF1c thi khi c\u1EAFm \u1ED5 \u0111\u0129a."
                }
            }
        } catch { }
    }

    if ($fullPath -match '(?i)(\$RECYCLE\.BIN|RECYCLER)[\\/]' -and $name -match '(?i)\.(exe|scr|vbs|bat|cmd|hta|ps1)$' -and $name -notmatch '(?i)^\$I') {
        return @{
            Severity = "CAO"
            Category = (U 'T\u1EC7p Th\u1EF1c thi \u1EA8n trong Th\u00F9ng r\u00E1c H\u1EC7 th\u1ED1ng ($RECYCLE.BIN)')
            Reason   = (U 'K\u1EBB t\u1EA5n c\u00F4ng v\u00E0 m\u00E3 \u0111\u1ED9c th\u01B0\u1EDDng gi\u1EA5u payload th\u1EF1c thi b\u00EAn trong th\u01B0 m\u1EE5c h\u1EC7 th\u1ED1ng $RECYCLE.BIN.')
        }
    }

    return $null
}

function Invoke-SecurityAudit {
    param(
        [ValidateSet("Quick", "Deep", "CustomPath")][string]$ScanMode = "Quick",
        [string[]]$CustomScanRoots = @(),
        [AllowNull()][System.Collections.IDictionary]$Mock = $null
    )
    if ($null -ne $Mock -and $Mock.Contains("Security")) { return $Mock["Security"] }

    $oldAuditEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
    $startTime = Get-Date
    $isAdmin   = Test-IsAdministrator
    if ($isAdmin -and (-not $Script:HasBackupPrivilege)) {
        $Script:HasBackupPrivilege = Enable-HighestProcessPrivileges
    }

    $findings = New-Object System.Collections.Generic.List[object]
    $defenderSummary = [ordered]@{
        StatusText        = U "Kh\u00F4ng \u0111\u1ECDc \u0111\u01B0\u1EE3c tr\u1EA1ng th\u00E1i Windows Defender (Ho\u1EB7c m\u00E1y d\u00F9ng Antivirus h\u00E3ng kh\u00E1c / M\u00F4i tr\u01B0\u1EDDng phi Windows)"
        RealtimeEnabled   = $false
        SignatureAgeDays  = -1
        ExclusionPaths    = @()
        ActiveThreats     = 0
        Tone              = "Warn"
    }

    # -----------------------------------------------------------------------
    # LAYER 1: MICROSOFT DEFENDER STATUS, THREAT HISTORY & EXCLUSION HOLES
    # -----------------------------------------------------------------------
    if ($Script:IsWindowsOs) {
        $oldDefEap = $ErrorActionPreference
        $ErrorActionPreference = "SilentlyContinue"
        try {
            if (Get-Command Get-MpComputerStatus -ErrorAction SilentlyContinue) {
                $mp = Get-MpComputerStatus -ErrorAction SilentlyContinue 2>$null
                if ($null -ne $mp) {
                    $rt = [bool](Get-PropValue $mp "RealTimeProtectionEnabled" $false)
                    $av = [bool](Get-PropValue $mp "AntivirusEnabled" $false)
                    $tp = [bool](Get-PropValue $mp "IsTamperProtected" $false)
                    $age = To-Int64 (Get-PropValue $mp "AntivirusSignatureAge" 0) 0

                    $defenderSummary.RealtimeEnabled  = $rt
                    $defenderSummary.SignatureAgeDays = $age

                    $rtText = U "\u0110ANG T\u1EAET (NGUY HI\u1EC2M!)"
                    if ($rt) { $rtText = U "\u0110ANG B\u1EACT (B\u1EA3o v\u1EC7 th\u1EDDi gian th\u1EF1c)" }
                    $tpText = U "T\u1EAFt"
                    if ($tp) { $tpText = U "B\u1EADt" }
                    $ageText = U "$age ng\u00E0y"
                    if ($age -lt 0 -or $age -ge 36500) {
                        $ageText = U "Ch\u01B0a c\u1EADp nh\u1EADt m\u1EABu m\u1EDBi"
                    }

                    $defenderSummary.StatusText = U "Antivirus: $av | Real-Time: $rtText | Tamper Protection: $tpText | D\u1EEF li\u1EC7u m\u1EABu virus: $ageText"
                    if ($rt -and $av) { $defenderSummary.Tone = "Good" }
                    else {
                        $defenderSummary.Tone = "Bad"
                        $findings.Add((New-SecurityFinding `
                            -Severity "CAO" `
                            -Category (U "B\u1EA3o v\u1EC7 Th\u1EDDi gian th\u1EF1c Windows Defender b\u1ECB T\u1EAET") `
                            -TargetPath "[Windows Defender Service / Policy]" `
                            -Reason (U "Real-Time Protection \u0111ang b\u1ECB v\u00F4 hi\u1EC7u h\u00F3a \u2014 d\u1EA5u hi\u1EC7u th\u01B0\u1EDDng g\u1EB7p khi m\u00E1y b\u1ECB c\u00E0i ph\u1EA7n m\u1EC1m crack ho\u1EB7c b\u1ECB m\u00E3 \u0111\u1ED9c kh\u00F3a Antivirus.") `
                            -CmdCleanup "powershell -Command `"Set-MpPreference -DisableRealtimeMonitoring `$false`"" `
                            -PsCleanup "Set-MpPreference -DisableRealtimeMonitoring `$false; Start-Service WinDefend"))
                    }
                }
            }

            if (Get-Command Get-MpPreference -ErrorAction SilentlyContinue) {
                $pref = Get-MpPreference -ErrorAction SilentlyContinue 2>$null
                $exPaths = @()
                if ($null -ne $pref -and $null -ne $pref.ExclusionPath) {
                    $exPaths = @($pref.ExclusionPath | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                }
                $defenderSummary.ExclusionPaths = $exPaths
                foreach ($ep in $exPaths) {
                    $sev = "CANH BAO"
                    $rsn = U "Th\u01B0 m\u1EE5c \u0111ang n\u1EB1m trong danh s\u00E1ch MI\u1EC4N QU\u00C9T (Exclusion) c\u1EE7a Windows Defender \u2014 Virus n\u1EB1m trong th\u01B0 m\u1EE5c n\u00E0y s\u1EBD kh\u00F4ng b\u1ECB Defender ch\u1EB7n."
                    if ($ep -match '(?i)(^[A-Z]:\\?$|\\Temp\b|\\AppData\b|\\ProgramData\b|\\Users\\Public\b|KMS|Crack|AutoPico|Patch|Tool)') {
                        $sev = "CAO"
                        $rsn = U "L\u1ED6 H\u1ED4NG NGHI\u00CAM TR\u1ECCNG: To\u00E0n b\u1ED9 \u1ED5 \u0111\u0129a ho\u1EB7c th\u01B0 m\u1EE5c nh\u1EA1y c\u1EA3m/ch\u1EE9a Crack ('$ep') b\u1ECB \u0111\u01B0a v\u00E0o danh s\u00E1ch lo\u1EA1i tr\u1EEB c\u1EE7a Windows Defender (90% do Virus/KMS t\u1EF1 ch\u00E8n \u0111\u1EC3 tr\u1ED1n qu\u00E9t!)."
                    }
                    $escEp = $ep -replace "'", "''"
                    $findings.Add((New-SecurityFinding `
                        -Severity $sev `
                        -Category (U "L\u1ED7 h\u1ED5ng Th\u01B0 m\u1EE5c Mi\u1EC5n qu\u00E9t (Defender Exclusion)") `
                        -TargetPath $ep `
                        -Reason $rsn `
                        -CmdCleanup "powershell -NoProfile -Command `"Remove-MpPreference -ExclusionPath '$escEp'`"" `
                        -PsCleanup "Remove-MpPreference -ExclusionPath '$escEp'"))
                }
            }

            if (Get-Command Get-MpThreatDetection -ErrorAction SilentlyContinue) {
                $threats = @(Get-MpThreatDetection -ErrorAction SilentlyContinue 2>$null)
                $defenderSummary.ActiveThreats = $threats.Count
                foreach ($th in ($threats | Select-Object -First 15)) {
                    $resList = @($th.Resources)
                    $resPath = "[Defender Threat Log]"
                    if ($resList.Count -gt 0) {
                        $resPath = ([string]$resList[0]) -replace '^file:_+', ''
                    }
                    $findings.Add((New-SecurityFinding `
                        -Severity "CAO" `
                        -Category (U "M\u1ED1i \u0111e d\u1ECDa \u0111\u01B0\u1EE3c Windows Defender ghi nh\u1EADn") `
                        -TargetPath $resPath `
                        -Reason (U ("Defender ThreatID $($th.ThreatID) (Process: $($th.ProcessName), Th\u1EDDi \u0111i\u1EC3m: $($th.InitialDetectionTime))")) `
                        -PsCleanup "Start-MpScan -ScanType QuickScan; Remove-MpThreat"))
                }
            }
        } catch {
        } finally {
            $ErrorActionPreference = $oldDefEap
        }
    }

    # -----------------------------------------------------------------------
    # LAYER 2: RUNNING PROCESS MASQUERADE & TEMP EXECUTION AUDIT
    # -----------------------------------------------------------------------
    if ($Script:IsWindowsOs) {
        $winDir = $env:SystemRoot
        if ([string]::IsNullOrWhiteSpace($winDir)) { $winDir = "C:\Windows" }
        $sys32  = (Join-Path $winDir "System32").ToLowerInvariant()
        $sysWow = (Join-Path $winDir "SysWOW64").ToLowerInvariant()
        $winLow = $winDir.ToLowerInvariant()

        $procs = @(Get-SafeCim -ClassName "Win32_Process")
        foreach ($pr in $procs) {
            $pName = [string](Get-PropValue $pr "Name" "")
            $pPath = [string](Get-PropValue $pr "ExecutablePath" "")
            $pPid  = [int](To-Int64 (Get-PropValue $pr "ProcessId" 0) 0)
            if ([string]::IsNullOrWhiteSpace($pPath)) { continue }
            $pLow  = $pPath.ToLowerInvariant()

            # Check Windows core system process masquerading outside System32/SysWOW64
            if ($pName -match '(?i)^(svchost|lsass|csrss|services|wininit|winlogon|smss|dwm|spoolsv|taskhostw)\.exe$') {
                $dirLow = (Split-Path -Parent $pLow)
                if ($dirLow -ne $sys32 -and $dirLow -ne $sysWow -and $pLow -notmatch '\\winsxs\\') {
                    $sig = Get-FileSignatureSummary -FilePath $pPath
                    $findings.Add((New-SecurityFinding `
                        -Severity "CAO" `
                        -Category (U "Ti\u1EBFn tr\u00ECnh Gi\u1EA3 m\u1EA1o T\u1EC7p H\u1EC7 th\u1ED1ng Windows (Process Masquerading)") `
                        -TargetPath $pPath `
                        -ProcessId $pPid `
                        -SignatureInfo $sig.Label `
                        -Sha256 (Get-SafeSha256 $pPath) `
                        -Reason (U "Ti\u1EBFn tr\u00ECnh '$pName' (PID: $pPid) \u0111ang ch\u1EA1y ngo\u00E0i th\u01B0 m\u1EE5c chu\u1EA9n System32 ('$pPath') \u2014 d\u1EA5u hi\u1EC7u c\u1EF1c k\u1EF3 nguy hi\u1EC3m c\u1EE7a Trojan/Backdoor!")))
                }
            }

            # Check unsigned processes running directly from Temp / Recycle.Bin / Users\Public
            if ($pLow -match '(?i)(\\appdata\\local\\temp\\|\\windows\\temp\\|\\\$recycle\.bin\\|\\users\\public\\)') {
                $sig = Get-FileSignatureSummary -FilePath $pPath
                if (-not $sig.IsValid) {
                    $findings.Add((New-SecurityFinding `
                        -Severity "TRUNG BINH" `
                        -Category (U "Ti\u1EBFn tr\u00ECnh Kh\u00F4ng Ch\u1EEF k\u00FD s\u1ED1 Ch\u1EA1y t\u1EEB Th\u01B0 m\u1EE5c T\u1EA1m / C\u00F4ng c\u1ED9ng") `
                        -TargetPath $pPath `
                        -ProcessId $pPid `
                        -SignatureInfo $sig.Label `
                        -Sha256 (Get-SafeSha256 $pPath) `
                        -Reason (U "Ti\u1EBFn tr\u00ECnh '$pName' (PID: $pPid) kh\u00F4ng c\u00F3 ch\u1EEF k\u00FD s\u1ED1 h\u1EE3p l\u1EC7 \u0111ang th\u1EF1c thi tr\u1EF1c ti\u1EBFp t\u1EEB v\u00F9ng t\u1EA1m '$pPath'.")))
                }
            }
        }
    }

    # -----------------------------------------------------------------------
    # LAYER 3: AUTORUNS / STARTUP REGISTRY & SCHEDULED TASKS AUDIT
    # -----------------------------------------------------------------------
    if ($Script:IsWindowsOs) {
        $oldL3Eap = $ErrorActionPreference
        $ErrorActionPreference = "SilentlyContinue"
        try {
            $runKeys = @(
                "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run",
                "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce",
                "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Run",
                "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run",
                "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce"
            )
            foreach ($rk in $runKeys) {
                if (-not (Test-Path -Path $rk -ErrorAction SilentlyContinue)) { continue }
                try {
                    $item = Get-Item -Path $rk -ErrorAction SilentlyContinue 2>$null
                    if ($null -eq $item) { continue }
                    foreach ($valName in $item.GetValueNames()) {
                        if ([string]::IsNullOrWhiteSpace($valName)) { continue }
                        $cmdVal = [string]$item.GetValue($valName)
                        if ($cmdVal -match '(?i)(powershell.*(?:-enc|-e\s+[A-Za-z0-9+/=]{20,}|frombase64string|downloadstring|iwr\s|irm\s)|mshta|wscript.*\.(?:vbs|js|jse)|cscript.*\.(?:vbs|js)|\\temp\\|\\users\\public\\|kmspico|autopico|kmsauto|xmrig)') {
                            $escRk  = $rk -replace "'", "''"
                            $escVal = $valName -replace "'", "''"
                            $regCmdPath = ($rk -replace '^HKLM:', 'HKLM' -replace '^HKCU:', 'HKCU')
                            $findings.Add((New-SecurityFinding `
                                -Severity "CAO" `
                                -Category (U "Kh\u00F3a Kh\u1EDFi \u0111\u1ED9ng Ng\u1EA7m \u0110\u00E1ng ng\u1EDD (Registry Autorun)") `
                                -TargetPath "[$rk] $valName" `
                                -Reason (U "Kh\u00F3a t\u1EF1 kh\u1EDFi \u0111\u1ED9ng c\u00F9ng Windows g\u1ECDi l\u1EC7nh m\u00E3 h\u00F3a/script ho\u1EB7c \u0111\u01B0\u1EDDng d\u1EABn t\u1EA1m \u0111\u00E1ng ng\u1EDD: $cmdVal") `
                                -CmdCleanup "reg delete `"$regCmdPath`" /v `"$valName`" /f" `
                                -PsCleanup "Remove-ItemProperty -Path '$escRk' -Name '$escVal' -Force"))
                        }
                    }
                } catch { }
            }

            try {
                if (Get-Command Get-ScheduledTask -ErrorAction SilentlyContinue) {
                    $tasks = @(Get-ScheduledTask -ErrorAction SilentlyContinue 2>$null | Where-Object { $_.TaskPath -notmatch '^\\Microsoft\\Windows\\' })
                    foreach ($tk in $tasks) {
                        $tName = "$($tk.TaskPath)$($tk.TaskName)"
                        $actStr = ""
                        foreach ($ac in @($tk.Actions)) {
                            $actStr += " $([string](Get-PropValue $ac 'Execute' '')) $([string](Get-PropValue $ac 'Arguments' ''))"
                        }
                        if ($tName -match '(?i)(AutoPico|KMSPico|KMSAuto|R@1n|HEU_KMS|XMRig)' -or $actStr -match '(?i)(powershell.*-enc|mshta|\\appdata\\local\\temp\\|autopico|kmsauto|xmrig)') {
                            $escTn = $tk.TaskName -replace "'", "''"
                            $escTp = $tk.TaskPath -replace "'", "''"
                            $findings.Add((New-SecurityFinding `
                                -Severity "CAO" `
                                -Category (U "T\u00E1c v\u1EE5 H\u1EB9n gi\u1EDD Ng\u1EA7m \u0110\u00E1ng ng\u1EDD (Scheduled Task)") `
                                -TargetPath "[ScheduledTask] $tName" `
                                -Reason (U "T\u00E1c v\u1EE5 ch\u1EA1y ng\u1EA7m \u0111\u1ECBnh k\u1EF3 \u0111\u00E1ng ng\u1EDD: $($actStr.Trim())") `
                                -CmdCleanup "schtasks /Delete /TN `"$tName`" /F" `
                                -PsCleanup "Unregister-ScheduledTask -TaskName '$escTn' -TaskPath '$escTp' -Confirm:`$false"))
                        }
                    }
                }
            } catch { }
        } finally {
            $ErrorActionPreference = $oldL3Eap
        }
    }

    # -----------------------------------------------------------------------
    # LAYER 4: HOSTS FILE SECURITY BLOCK AUDIT
    # -----------------------------------------------------------------------
    if ($Script:IsWindowsOs) {
        $hostsFile = Join-Path $env:SystemRoot "System32\drivers\etc\hosts"
        $blockedDoms = @(Get-HostsBlockedDomains)
        $avBlocked = @($blockedDoms | Where-Object { $_ -match '(?i)(virustotal|windowsupdate|microsoft\.com|defender|malwarebytes|kaspersky|bitdefender|eset|norton|avast|symantec)' })
        if ($avBlocked.Count -gt 0) {
            $sampleAv = (@($avBlocked | Select-Object -First 5) -join ", ")
            $findings.Add((New-SecurityFinding `
                -Severity "CAO" `
                -Category (U "Virus Ch\u1EB7n M\u00E1y ch\u1EE7 Antivirus / Windows Update trong File Hosts") `
                -TargetPath $hostsFile `
                -Reason (U "File hosts b\u1ECB ch\u00E8n d\u00F2ng ch\u1EB7n c\u00E1c trang di\u1EC7t virus / c\u1EADp nh\u1EADt b\u1EA3o m\u1EADt ($sampleAv) \u2014 h\u00E0nh vi \u0111\u1EB7c tr\u01B0ng c\u1EE7a Virus/Malware!") `
                -CmdCleanup "attrib -r -s -h `"$hostsFile`" & notepad.exe `"$hostsFile`"" `
                -PsCleanup "Clear-Content -LiteralPath '$hostsFile' -Force # Hoac mo sua thu cong bang Notepad Admin"))
        }
    }

    # -----------------------------------------------------------------------
    # LAYER 5: FILE SYSTEM MALWARE / HACKTOOL / CRACK SCAN (QUICK / DEEP / CUSTOM)
    # -----------------------------------------------------------------------
    $scanRoots = New-Object System.Collections.Generic.List[string]
    if ($ScanMode -eq "CustomPath" -and $CustomScanRoots.Count -gt 0) {
        foreach ($cr in $CustomScanRoots) {
            if (Test-Path -LiteralPath $cr) { $scanRoots.Add($cr) }
        }
    } elseif ($Script:IsWindowsOs) {
        if ($ScanMode -eq "Deep") {
            $fixedDrives = @(Get-SafeCim -ClassName "Win32_LogicalDisk" -Filter "DriveType=3 OR DriveType=2")
            foreach ($fd in $fixedDrives) {
                $dRoot = [string](Get-PropValue $fd "DeviceID" "")
                if (-not [string]::IsNullOrWhiteSpace($dRoot)) {
                    $scanRoots.Add("$dRoot\")
                }
            }
        } else {
            # Quick high-risk target directories
            $candidates = @(
                $env:TEMP,
                "$env:SystemRoot\Temp",
                $env:APPDATA,
                $env:LOCALAPPDATA,
                $env:ProgramData,
                "$env:PUBLIC",
                "$env:USERPROFILE\Desktop",
                "$env:USERPROFILE\Downloads",
                "$env:USERPROFILE\Documents",
                "$env:ProgramFiles\KMSPico",
                "${env:ProgramFiles(x86)}\KMSPico",
                'C:\$Recycle.Bin'
            )
            foreach ($c in $candidates) {
                if (-not [string]::IsNullOrWhiteSpace($c) -and (Test-Path -LiteralPath $c)) {
                    $scanRoots.Add($c)
                }
            }
        }
    }

    $targetExts = @{
        ".exe" = $true; ".dll" = $true; ".scr" = $true; ".bat" = $true; ".cmd" = $true
        ".vbs" = $true; ".vbe" = $true; ".js"  = $true; ".jse" = $true; ".hta" = $true
        ".ps1" = $true; ".pif" = $true; ".com" = $true; ".msi" = $true; ".inf" = $true
    }
    $skipDirsRegex = '(?i)\\(Windows\\WinSxS|Windows\\SoftwareDistribution|Windows\\Installer|Windows\\servicing|Windows\\Assembly|System Volume Information|\$WinREAgent|node_modules|\.git|packages)\\?$'

    $scannedFiles = 0
    $visitedPaths = @{}

    $dirQueue = New-Object System.Collections.Generic.Queue[string]
    foreach ($sr in $scanRoots) {
        $dirQueue.Enqueue($sr)
    }

    while ($dirQueue.Count -gt 0) {
        $currDir = $dirQueue.Dequeue()
        if ([string]::IsNullOrWhiteSpace($currDir)) { continue }
        $normDir = $currDir.TrimEnd('\', '/').ToLowerInvariant()
        if ($visitedPaths.ContainsKey($normDir)) { continue }
        $visitedPaths[$normDir] = $true

        if ($currDir -match $skipDirsRegex) { continue }

        # Enumerate files in current directory safely without crashing on Access Denied
        $filesInDir = @()
        try {
            $di = New-Object System.IO.DirectoryInfo($currDir)
            $filesInDir = @($di.GetFiles())
        } catch {
            $filesInDir = @()
        }

        foreach ($fi in $filesInDir) {
            $ext = ""
            if (-not [string]::IsNullOrEmpty($fi.Extension)) {
                $ext = $fi.Extension.ToLowerInvariant()
            }
            if (-not $targetExts.ContainsKey($ext)) { continue }

            $scannedFiles++
            if (($scannedFiles % 400) -eq 0) {
                Write-Progress -Activity (U "\u0110ang qu\u00E9t Virus / Hack Tools / Crack tr\u00EAn h\u1EC7 th\u1ED1ng...") `
                    -Status (U "\u0110\u00E3 ki\u1EC3m tra $scannedFiles t\u1EC7p th\u1EF1c thi \u2014 \u0110ang qu\u00E9t: $currDir")
            }

            $hit = Test-SuspiciousFileCandidate -FileObj $fi
            if ($null -ne $hit) {
                $sig = Get-FileSignatureSummary -FilePath $fi.FullName
                # Skip false positives on genuinely signed Microsoft / Adobe / Autodesk / Google binaries
                if ($sig.IsValid -and $sig.Signer -match '(?i)(Microsoft|Adobe|Autodesk|Google|Intel|NVIDIA|Advanced Micro Devices|Realtek|Dell|HP|Lenovo|ASUS)') {
                    continue
                }
                $sha = Get-SafeSha256 -FilePath $fi.FullName
                $findings.Add((New-SecurityFinding `
                    -Severity $hit.Severity `
                    -Category $hit.Category `
                    -TargetPath $fi.FullName `
                    -Reason $hit.Reason `
                    -Sha256 $sha `
                    -SignatureInfo $sig.Label))
            }
        }

        # Enqueue child directories (skip ReparsePoints/Symlinks to prevent infinite loops!)
        try {
            $di2 = New-Object System.IO.DirectoryInfo($currDir)
            foreach ($sub in $di2.GetDirectories()) {
                $isReparse = (($sub.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0)
                if (-not $isReparse) {
                    $dirQueue.Enqueue($sub.FullName)
                }
            }
        } catch { }
    }

    Write-Progress -Activity (U "\u0110ang qu\u00E9t Virus / Hack Tools / Crack tr\u00EAn h\u1EC7 th\u1ED1ng...") -Completed

    $elapsedSec = [Math]::Round(((Get-Date) - $startTime).TotalSeconds, 1)
    $highCount  = @($findings | Where-Object { $_.Severity -eq "CAO" }).Count
    $medCount   = @($findings | Where-Object { $_.Severity -eq "TRUNG BINH" }).Count
    $warnCount  = @($findings | Where-Object { $_.Severity -eq "CANH BAO" }).Count

    return [ordered]@{
        ScanMode        = $ScanMode
        IsAdmin         = $isAdmin
        BackupPrivilege = $Script:HasBackupPrivilege
        ScannedFiles    = $scannedFiles
        ElapsedSeconds  = $elapsedSec
        Defender        = $defenderSummary
        Findings        = $findings.ToArray()
        HighRiskCount   = $highCount
        MediumRiskCount = $medCount
        WarningCount    = $warnCount
    }
    } finally {
        $ErrorActionPreference = $oldAuditEap
    }
}

function Save-SecurityCleanupGuide {
    param([Parameter(Mandatory = $true)]$SecurityResult)
    $desk = [Environment]::GetFolderPath("Desktop")
    if ([string]::IsNullOrWhiteSpace($desk) -or (-not (Test-Path -LiteralPath $desk -ErrorAction SilentlyContinue))) {
        $desk = (Get-Location).Path
    }
    $stamp   = (Get-Date).ToString("yyyyMMdd_HHmmss")
    $outFile = Join-Path $desk "HuongDan_DonDep_BaoMat_$($env:COMPUTERNAME)_$stamp.txt"

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine((U "========================================================================="))
    [void]$sb.AppendLine((U "H\u01AF\u1EDANG D\u1EAAN \u0110\u01AF\u1EDCNG D\u1EAAN T\u1EDAI FILE & C\u00C2U L\u1EC6NH D\u1ECCN D\u1EB8P VIRUS / HACK TOOLS"))
    [void]$sb.AppendLine($Script:CopyrightText)
    [void]$sb.AppendLine((U "Th\u1EDDi gian qu\u00E9t: $(Get-Date -Format 'dd/MM/yyyy HH:mm:ss') | T\u1ED5ng ph\u00E1t hi\u1EC7n: $($SecurityResult.Findings.Count)"))
    [void]$sb.AppendLine((U "L\u01AFU \u00DD: Ki\u1EC3m tra k\u1EF9 \u0111\u01B0\u1EDDng d\u1EABn t\u1EC7p tr\u01B0\u1EDBc khi copy c\u00E2u l\u1EC7nh ch\u1EA1y trong CMD/PowerShell (Admin)!"))
    [void]$sb.AppendLine((U "========================================================================="))
    [void]$sb.AppendLine("")

    $idx = 0
    foreach ($f in $SecurityResult.Findings) {
        $idx++
        [void]$sb.AppendLine((U "[$idx] M\u1EE8C \u0110\u1ED8: $($f.Severity) | $($f.Category)"))
        [void]$sb.AppendLine((U "    - V\u1ECB tr\u00ED / \u0110\u01B0\u1EDDng d\u1EABn : $($f.TargetPath)"))
        if (-not [string]::IsNullOrWhiteSpace($f.ExplorerJump)) {
            [void]$sb.AppendLine((U "    - M\u1EDF nhanh v\u1ECB tr\u00ED file: $($f.ExplorerJump)"))
        }
        [void]$sb.AppendLine((U "    - L\u00FD do ph\u00E1t hi\u1EC7n    : $($f.Reason)"))
        [void]$sb.AppendLine((U "    - SHA-256 / Ch\u1EEF k\u00FD   : $($f.Sha256) | $($f.SignatureInfo)"))
        [void]$sb.AppendLine((U "    - L\u1EC7nh CMD d\u1ECDn s\u1EA1ch  : $($f.CmdCleanup)"))
        [void]$sb.AppendLine((U "    - L\u1EC7nh PS d\u1ECDn s\u1EA1ch   : $($f.PsCleanup)"))
        [void]$sb.AppendLine("")
    }

    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText($outFile, $sb.ToString(), $utf8Bom)
    return $outFile
}

function Show-SecurityAuditReport {
    param(
        [ValidateSet("Quick", "Deep")][string]$ScanMode = "Quick",
        [switch]$InteractivePrompt
    )

    $modeTitle = U "QU\u00C9T NHANH V\u00D9NG TR\u1ECCNG Y\u1EBEU, TI\u1EBEN TR\u00CCNH, STARTUP & DEFENDER EXCLUSIONS"
    if ($ScanMode -eq "Deep") {
        $modeTitle = U "QU\u00C9T S\u00C2U TO\u00C0N B\u1ED8 \u1ED4 \u0110\u0128A (FULL DISK DEEP SCAN \u2014 QUY\u1EC0N H\u1EA0N CAO NH\u1EA4T)"
    }

    Write-SectionHeader -Title $modeTitle `
        -Subtitle (U "Nguy\u00EAn t\u1EAFc An to\u00E0n: KH\u00D4NG t\u1EF1 \u0111\u1ED9ng x\u00F3a file ng\u1EA7m \u2014 Ch\u1EC9 r\u00F5 link t\u1EDBi t\u1EADn file & sinh s\u1EB5n c\u00E2u l\u1EC7nh CMD/PowerShell d\u1ECDn d\u1EB9p")

    if (-not (Test-IsAdministrator) -and $Script:IsWindowsOs) {
        Write-Host (U "  [!] L\u01B0u \u00FD: B\u1EA1n \u0111ang ch\u1EA1y \u1EDF quy\u1EC1n User th\u01B0\u1EDDng. \u0110\u1EC3 \u0111\u1ECDc xuy\u00EAn to\u00E0n b\u1ED9 th\u01B0 m\u1EE5c h\u1EC7 th\u1ED1ng & Scheduled Tasks, n\u00EAn ch\u1EA1y v\u1EDBi quy\u1EC1n Administrator!") -ForegroundColor Yellow
    }

    $Script:AuditCache.CollectedAt = Get-Date
    $Script:AuditCache.Security = Invoke-SecurityAudit -ScanMode $ScanMode
    $sec = $Script:AuditCache.Security

    $privNote = U "User th\u01B0\u1EDDng (Gi\u1EDBi h\u1EA1n m\u1ED9t s\u1ED1 th\u01B0 m\u1EE5c h\u1EC7 th\u1ED1ng)"
    $privTone = "Warn"
    if ($sec.IsAdmin) {
        $privNote = U "ADMINISTRATOR CAO NH\u1EA4T (SeBackupPrivilege: $($sec.BackupPrivilege))"
        $privTone = "Good"
    }

    $sumTone = "Good"
    $sumText = U "KH\u00D4NG PH\u00C1T HI\u1EC6N M\u00C3 \u0110\u1ED8C / HACK TOOLS \u0110\u00C1NG NG\u1EDC (0 c\u1EA3nh b\u00E1o)"
    if ($sec.Findings.Count -gt 0) {
        if ($sec.HighRiskCount -gt 0) { $sumTone = "Bad" } else { $sumTone = "Warn" }
        $sumText = U ("PH\u00C1T HI\u1EC6N $($sec.Findings.Count) M\u1EE4C NGHI V\u1EA4N (Nguy hi\u1EC3m Cao: $($sec.HighRiskCount) | Trung b\u00ECnh: $($sec.MediumRiskCount) | C\u1EA3nh b\u00E1o: $($sec.WarningCount))")
    }

    Write-KeyValueTable -Rows @(
        (New-KvRow (U "Ch\u1EBF \u0111\u1ED9 & Quy\u1EC1n h\u1EA1n Qu\u00E9t") "$ScanMode Scan  |  $privNote" $privTone)
        (New-KvRow (U "S\u1ED1 t\u1EC7p th\u1EF1c thi \u0111\u00E3 ki\u1EC3m tra") (U "$($sec.ScannedFiles) t\u1EC7p th\u1EF1c thi/script trong $($sec.ElapsedSeconds) gi\u00E2y"))
        (New-KvRow (U "Tr\u1EA1ng th\u00E1i Windows Defender") $sec.Defender.StatusText $sec.Defender.Tone)
        (New-KvRow (U "T\u1ED5ng k\u1EBFt An to\u00E0n H\u1EC7 th\u1ED1ng") $sumText $sumTone)
    )

    if ($sec.Findings.Count -gt 0) {
        Write-SectionHeader -Title (U "CHI TI\u1EBET C\u00C1C PH\u1EA6N T\u1EEC PH\u00C1T HI\u1EC6N, LINK T\u1EDAI FILE & C\u00C2U L\u1EC6NH D\u1ECCN D\u1EB8P S\u1EA0CH")
        $fRows = New-Object System.Collections.Generic.List[object]
        $idx = 0
        foreach ($f in $sec.Findings) {
            $idx++
            $fTone = "Warn"
            if ($f.Severity -eq "CAO") { $fTone = "Bad" }

            $detailLines = New-Object System.Collections.Generic.List[string]
            $detailLines.Add((U "Ph\u00E2n lo\u1EA1i      : [$($f.Severity)] $($f.Category)"))
            $detailLines.Add((U "\u0110\u01B0\u1EDDng d\u1EABn File : $($f.TargetPath)"))
            if (-not [string]::IsNullOrWhiteSpace($f.ExplorerJump)) {
                $detailLines.Add((U "L\u1EC7nh m\u1EDF t\u1EDBi File: $($f.ExplorerJump)"))
            }
            $detailLines.Add((U "Chi ti\u1EBFt l\u00FD do : $($f.Reason)"))
            if ($f.Sha256 -ne "N/A") {
                $detailLines.Add((U "M\u00E3 b\u0103m SHA-256 : $($f.Sha256) | $($f.SignatureInfo)"))
            }
            $detailLines.Add((U "L\u1EC7nh CMD x\u00F3a   : $($f.CmdCleanup)"))
            $detailLines.Add((U "L\u1EC7nh PS x\u00F3a    : $($f.PsCleanup)"))

            $fRows.Add((New-KvRow (U "Ph\u00E1t hi\u1EC7n #$idx [$($f.Severity)]") ($detailLines -join "`n") $fTone))
        }
        Write-KeyValueTable -Rows $fRows.ToArray()

        if ($InteractivePrompt -and $Script:IsWindowsOs) {
            Write-Host ""
            Write-Host (U "  [TI\u1EC6N \u00CDCH H\u1ED6 TR\u1EE2 X\u1EEC L\u00DD NHANH]:") -ForegroundColor Cyan
            Write-Host (U "   - Nh\u1EADp s\u1ED1 th\u1EE9 t\u1EF1 (1..$($sec.Findings.Count)) \u0111\u1EC3 M\u1EDE TH\u01AF M\u1EE4C WINDOWS EXPLORER tr\u1ECF th\u1EB3ng t\u1EDBi file \u0111\u00F3") -ForegroundColor Gray
            Write-Host (U "   - Nh\u1EADp 'S' \u0111\u1EC3 xu\u1EA5t to\u00E0n b\u1ED9 \u0111\u01B0\u1EDDng d\u1EABn & c\u00E2u l\u1EC7nh CMD/PowerShell d\u1ECDn d\u1EB9p ra file .TXT ngo\u00E0i Desktop") -ForegroundColor Gray
            Write-Host (U "   - Nh\u1EA5n Enter \u0111\u1EC3 b\u1ECF qua v\u00E0 ti\u1EBFp t\u1EE5c") -ForegroundColor Gray
            $ans = Read-Host (U "  L\u1EF1a ch\u1ECDn c\u1EE7a b\u1EA1n")
            if (-not [string]::IsNullOrWhiteSpace($ans)) {
                $ansTrim = $ans.Trim()
                if ($ansTrim -match '^[Ss]$') {
                    $savedTxt = Save-SecurityCleanupGuide -SecurityResult $sec
                    Write-Host (U "  [+] \u0110\u00E3 l\u01B0u t\u1EC7p h\u01B0\u1EDBng d\u1EABn l\u1EC7nh d\u1ECDn d\u1EB9p t\u1EA1i: $savedTxt") -ForegroundColor Green
                } elseif ($ansTrim -match '^\d+$') {
                    $selNum = [int]$ansTrim
                    if ($selNum -ge 1 -and $selNum -le $sec.Findings.Count) {
                        $targetF = $sec.Findings[$selNum - 1]
                        if (-not [string]::IsNullOrWhiteSpace($targetF.TargetPath) -and ($targetF.TargetPath -notmatch '^\[') -and (Test-Path -LiteralPath $targetF.TargetPath -ErrorAction SilentlyContinue)) {
                            Start-Process -FilePath "explorer.exe" -ArgumentList "/select,`"$($targetF.TargetPath)`""
                            Write-Host (U "  [+] \u0110\u00E3 m\u1EDF Windows Explorer tr\u1ECF t\u1EDBi: $($targetF.TargetPath)") -ForegroundColor Green
                        } else {
                            Write-Host (U "  [!] M\u1EE5c #$selNum l\u00E0 kh\u00F3a Registry/Policy/Task (kh\u00F4ng ph\u1EA3i file tr\u00EAn \u1ED5 \u0111\u0129a): $($targetF.TargetPath)") -ForegroundColor Yellow
                        }
                    }
                }
            }
        }
    }
}

# ---------------------------------------------------------------------------
# 10. PURE .NET OPENXML MICROSOFT WORD (.DOCX) REPORT EXPORTER (ZERO-OFFICE)
# ---------------------------------------------------------------------------
function Escape-XmlText {
    param([AllowNull()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return "" }
    # Strip invalid XML 1.0 control characters (0x00-0x08, 0x0B, 0x0C, 0x0E-0x1F)
    $clean = [regex]::Replace($Text, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
    return [System.Security.SecurityElement]::Escape($clean)
}

function New-WordParagraphXml {
    param(
        [AllowNull()][string]$Text,
        [string]$Align = "left",
        [int]$FontSizeHalfPt = 20,
        [bool]$Bold = $false,
        [bool]$Italic = $false,
        [string]$ColorHex = "1F2937",
        [string]$FillHex = "",
        [int]$SpaceBefore = 40,
        [int]$SpaceAfter = 60,
        [bool]$KeepNext = $false
    )
    $pPr = New-Object System.Text.StringBuilder
    [void]$pPr.Append("<w:pPr>")
    if ($KeepNext) { [void]$pPr.Append("<w:keepNext/>") }
    if (-not [string]::IsNullOrWhiteSpace($FillHex)) {
        [void]$pPr.Append("<w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$FillHex`"/>")
    }
    [void]$pPr.Append("<w:spacing w:before=`"$SpaceBefore`" w:after=`"$SpaceAfter`" w:line=`"276`" w:lineRule=`"auto`"/>")
    [void]$pPr.Append("<w:jc w:val=`"$Align`"/>")
    [void]$pPr.Append("</w:pPr>")

    $rPr = New-Object System.Text.StringBuilder
    [void]$rPr.Append("<w:rPr>")
    [void]$rPr.Append("<w:rFonts w:ascii=`"Segoe UI`" w:hAnsi=`"Segoe UI`" w:cs=`"Segoe UI`"/>")
    if ($Bold)   { [void]$rPr.Append("<w:b/><w:bCs/>") }
    if ($Italic) { [void]$rPr.Append("<w:i/><w:iCs/>") }
    [void]$rPr.Append("<w:color w:val=`"$ColorHex`"/>")
    [void]$rPr.Append("<w:sz w:val=`"$FontSizeHalfPt`"/><w:szCs w:val=`"$FontSizeHalfPt`"/>")
    [void]$rPr.Append("</w:rPr>")

    $safeText = ""
    if ($null -ne $Text) { $safeText = $Text }
    $lines = $safeText -replace "`r`n", "`n" -split "`n"

    $runs = New-Object System.Text.StringBuilder
    [void]$runs.Append("<w:r>")
    [void]$runs.Append($rPr.ToString())
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($i -gt 0) { [void]$runs.Append("<w:br/>") }
        $escaped = Escape-XmlText $lines[$i]
        [void]$runs.Append("<w:t xml:space=`"preserve`">$escaped</w:t>")
    }
    [void]$runs.Append("</w:r>")

    return "<w:p>$($pPr.ToString())$($runs.ToString())</w:p>"
}

function New-WordSectionHeadingXml {
    param([string]$HeadingText)
    $escaped = Escape-XmlText $HeadingText
    return @"
<w:p>
  <w:pPr>
    <w:keepNext/>
    <w:pBdr>
      <w:left w:val="single" w:sz="24" w:space="6" w:color="0284C7"/>
      <w:bottom w:val="single" w:sz="6" w:space="4" w:color="BAE6FD"/>
    </w:pBdr>
    <w:shd w:val="clear" w:color="auto" w:fill="F0F9FF"/>
    <w:spacing w:before="220" w:after="100"/>
  </w:pPr>
  <w:r>
    <w:rPr>
      <w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:cs="Segoe UI"/>
      <w:b/><w:bCs/>
      <w:color w:val="0C4A6E"/>
      <w:sz w:val="23"/><w:szCs w:val="23"/>
    </w:rPr>
    <w:t xml:space="preserve">  $escaped</w:t>
  </w:r>
</w:p>
"@
}

function New-WordTableXml {
    param(
        [Parameter(Mandatory = $true)][string[]]$Headers,
        [Parameter(Mandatory = $true)][int[]]$ColWidthsDxa,
        [AllowEmptyCollection()][AllowNull()][array]$Rows = @()
    )
    $sb = New-Object System.Text.StringBuilder
    $totalW = 0
    foreach ($cw in $ColWidthsDxa) { $totalW += $cw }

    [void]$sb.Append(@"
<w:tbl>
  <w:tblPr>
    <w:tblW w:w="$totalW" w:type="dxa"/>
    <w:jc w:val="center"/>
    <w:tblBorders>
      <w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
      <w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
      <w:bottom w:val="single" w:sz="8" w:space="0" w:color="94A3B8"/>
      <w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
      <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>
      <w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>
    </w:tblBorders>
    <w:tblCellMar>
      <w:top w:w="75" w:type="dxa"/>
      <w:left w:w="110" w:type="dxa"/>
      <w:bottom w:w="75" w:type="dxa"/>
      <w:right w:w="110" w:type="dxa"/>
    </w:tblCellMar>
  </w:tblPr>
  <w:tblGrid>
"@)
    foreach ($cw in $ColWidthsDxa) {
        [void]$sb.Append("    <w:gridCol w:w=`"$cw`"/>`n")
    }
    [void]$sb.Append("  </w:tblGrid>`n")

    # Header Row
    [void]$sb.Append("  <w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>`n")
    for ($c = 0; $c -lt $Headers.Count; $c++) {
        $cw = $ColWidthsDxa[$c]
        $hPara = New-WordParagraphXml -Text $Headers[$c] -Bold $true -ColorHex "FFFFFF" -FontSizeHalfPt 19 -SpaceBefore 20 -SpaceAfter 20
        [void]$sb.Append("    <w:tc><w:tcPr><w:tcW w:w=`"$cw`" w:type=`"dxa`"/><w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"0F3D5E`"/><w:vAlign w:val=`"center`"/></w:tcPr>$hPara</w:tc>`n")
    }
    [void]$sb.Append("  </w:tr>`n")

    # Data Rows
    for ($r = 0; $r -lt $Rows.Count; $r++) {
        $rowObj = $Rows[$r]
        $cells  = @($rowObj.Cells)
        $tone   = [string](Get-PropValue $rowObj "Tone" "Default")

        $rowFill = "FFFFFF"
        if (($r % 2) -eq 1) { $rowFill = "F8FAFC" }
        $valColor = "1E293B"
        switch ($tone) {
            "Good"   { $rowFill = "F0FDF4"; $valColor = "166534" }
            "Warn"   { $rowFill = "FFFBEB"; $valColor = "92400E" }
            "Bad"    { $rowFill = "FEF2F2"; $valColor = "991B1B" }
            "Accent" { $valColor = "0369A1" }
        }

        [void]$sb.Append("  <w:tr><w:trPr><w:cantSplit/></w:trPr>`n")
        for ($c = 0; $c -lt $ColWidthsDxa.Count; $c++) {
            $cw = $ColWidthsDxa[$c]
            $cellText = ""
            if ($c -lt $cells.Count -and $null -ne $cells[$c]) {
                $cellText = [string]$cells[$c]
            }
            $isFirstCol = ($c -eq 0)
            $cColor = $valColor
            if ($isFirstCol -and $tone -in @("Default", "Accent")) { $cColor = "0F172A" }
            $pXml = New-WordParagraphXml -Text $cellText -Bold $isFirstCol -ColorHex $cColor -FontSizeHalfPt 18 -SpaceBefore 20 -SpaceAfter 20
            [void]$sb.Append("    <w:tc><w:tcPr><w:tcW w:w=`"$cw`" w:type=`"dxa`"/><w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$rowFill`"/><w:vAlign w:val=`"top`"/></w:tcPr>$pXml</w:tc>`n")
        }
        [void]$sb.Append("  </w:tr>`n")
    }

    [void]$sb.Append("</w:tbl>`n")
    return $sb.ToString()
}

function Write-ZipEntryUtf8 {
    param(
        [Parameter(Mandatory = $true)][System.IO.Compression.ZipArchive]$Archive,
        [Parameter(Mandatory = $true)][string]$EntryPath,
        [Parameter(Mandatory = $true)][string]$XmlContent
    )
    $entry = $Archive.CreateEntry($EntryPath, [System.IO.Compression.CompressionLevel]::Optimal)
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $stream = $entry.Open()
    $writer = New-Object System.IO.StreamWriter($stream, $utf8NoBom)
    try {
        $writer.Write($XmlContent)
        $writer.Flush()
    } finally {
        $writer.Dispose()
        $stream.Dispose()
    }
}

function Ensure-FullAuditCacheForReport {
    param([AllowNull()][System.Collections.IDictionary]$Mock = $null)
    if ($null -eq $Script:AuditCache.CollectedAt) {
        $Script:AuditCache.CollectedAt = Get-Date
    }
    if ($null -eq $Script:AuditCache.System) {
        $Script:AuditCache.System = Collect-SystemAndOsInfo -Mock $Mock
    }
    if ($null -eq $Script:AuditCache.Cpu) {
        $Script:AuditCache.Cpu = Collect-CpuInfo -Mock $Mock
    }
    if ($null -eq $Script:AuditCache.Ram -or $null -eq $Script:AuditCache.Board) {
        $rb = Collect-RamAndBoardInfo -SystemInfo $Script:AuditCache.System -CpuInfo $Script:AuditCache.Cpu -Mock $Mock
        $Script:AuditCache.Ram   = $rb.Ram
        $Script:AuditCache.Board = $rb.Board
    }
    if ($null -eq $Script:AuditCache.Storage) {
        $Script:AuditCache.Storage = Collect-StorageInfo -Mock $Mock
    }
    if ($null -eq $Script:AuditCache.Gpu) {
        $Script:AuditCache.Gpu = Collect-GpuAndMonitorInfo -UsableSystemRamBytes ([int64]$Script:AuditCache.Ram.UsableBytes) -Mock $Mock
    }
    if ($null -eq $Script:AuditCache.Peripherals) {
        $Script:AuditCache.Peripherals = Collect-PeripheralsInfo -Mock $Mock
    }
    if ($null -eq $Script:AuditCache.Licenses) {
        $Script:AuditCache.Licenses = Collect-LicenseAuditBundle -Mock $Mock
    }
    if ($null -eq $Script:AuditCache.Security) {
        $Script:AuditCache.Security = Invoke-SecurityAudit -ScanMode "Quick" -Mock $Mock
    }
}

function Export-AuditWordDocx {
    param(
        [string]$TargetFilePath = "",
        [AllowNull()][System.Collections.IDictionary]$Mock = $null,
        [switch]$AutoOpen
    )

    Ensure-FullAuditCacheForReport -Mock $Mock

    $sys = $Script:AuditCache.System
    $cpu = $Script:AuditCache.Cpu
    $brd = $Script:AuditCache.Board
    $ram = $Script:AuditCache.Ram
    $sto = $Script:AuditCache.Storage
    $gpu = $Script:AuditCache.Gpu
    $per = $Script:AuditCache.Peripherals
    $lic = $Script:AuditCache.Licenses
    $sec = $Script:AuditCache.Security

    if ([string]::IsNullOrWhiteSpace($TargetFilePath)) {
        $outDir = ""
        try { $outDir = [Environment]::GetFolderPath("Desktop") } catch { $outDir = "" }
        if ([string]::IsNullOrWhiteSpace($outDir) -or (-not (Test-Path -LiteralPath $outDir -ErrorAction SilentlyContinue))) {
            $outDir = (Get-Location).Path
        }
        $safeComp = ($sys.ComputerName -replace '[^A-Za-z0-9_\-]', '_')
        $stamp    = (Get-Date).ToString("yyyyMMdd_HHmmss")
        $TargetFilePath = Join-Path $outDir "BienBan_NghiemThu_MayTinh_${safeComp}_${stamp}.docx"
    }

    $parentDir = Split-Path -Parent $TargetFilePath
    if (-not [string]::IsNullOrWhiteSpace($parentDir) -and (-not (Test-Path -LiteralPath $parentDir -ErrorAction SilentlyContinue))) {
        New-Item -ItemType Directory -Path $parentDir -Force -ErrorAction SilentlyContinue | Out-Null
    }
    if (Test-Path -LiteralPath $TargetFilePath -ErrorAction SilentlyContinue) {
        try {
            Remove-Item -LiteralPath $TargetFilePath -Force -ErrorAction Stop
        } catch {
            $TargetFilePath = ($TargetFilePath -replace '\.docx$', '') + "_" + (Get-Date).ToString("HHmmss") + ".docx"
        }
    }

    try {
        Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    } catch { }

    $body = New-Object System.Text.StringBuilder

    # Document Title Banner
    [void]$body.Append((New-WordParagraphXml -Text (U "C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM") -Align "center" -Bold $true -FontSizeHalfPt 22 -ColorHex "0F172A" -SpaceBefore 0 -SpaceAfter 20))
    [void]$body.Append((New-WordParagraphXml -Text (U "\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc") -Align "center" -Bold $true -FontSizeHalfPt 20 -ColorHex "334155" -SpaceBefore 0 -SpaceAfter 140))
    [void]$body.Append((New-WordParagraphXml -Text (U "BI\u00CAN B\u1EA2N KI\u1EC2M TRA, NGHI\u1EC6M THU C\u1EA4U H\u00CCNH PH\u1EA6N C\u1EE8NG, B\u1EA2N QUY\u1EC0N PH\u1EA6N M\u1EC0M & AN TO\u00C0N TH\u00D4NG TIN M\u00C1Y T\u00CDNH") -Align "center" -Bold $true -FontSizeHalfPt 26 -ColorHex "0C4A6E" -FillHex "E0F2FE" -SpaceBefore 80 -SpaceAfter 80))
    [void]$body.Append((New-WordParagraphXml -Text $Script:CopyrightText -Align "center" -Italic $true -Bold $true -FontSizeHalfPt 19 -ColorHex "0369A1" -SpaceBefore 20 -SpaceAfter 120))

    $reportTime = (Get-Date).ToString("dd/MM/yyyy HH:mm:ss")
    [void]$body.Append((New-WordParagraphXml -Text (U "Th\u1EDDi \u0111i\u1EC3m ki\u1EC3m tra: $reportTime  |  T\u00EAn m\u00E1y: $($sys.ComputerName)") -Align "center" -FontSizeHalfPt 18 -ColorHex "475569" -SpaceBefore 0 -SpaceAfter 160))

    # EXECUTIVE SUMMARY TABLE
    [void]$body.Append((New-WordSectionHeadingXml (U "T\u00D3M T\u1EAET K\u1EBET QU\u1EA2 NGHI\u1EC6M THU T\u1ED4NG QUAN")))
    $secStatusShort = U "An to\u00E0n (0 ph\u00E1t hi\u1EC7n nghi v\u1EA5n)"
    $secToneShort   = "Good"
    if ($sec.Findings.Count -gt 0) {
        $secStatusShort = U "Ph\u00E1t hi\u1EC7n $($sec.Findings.Count) c\u1EA3nh b\u00E1o (Nguy hi\u1EC3m cao: $($sec.HighRiskCount))"
        $secToneShort   = "Bad"
    }
    $diskShort = (@($sto.PhysicalDisks | ForEach-Object { "$($_.Model) ($($_.CapacityText))" }) -join " ; ")
    if ([string]::IsNullOrWhiteSpace($diskShort)) { $diskShort = "N/A" }

    [void]$body.Append((New-WordTableXml `
        -Headers @((U "H\u1EA1ng m\u1EE5c Nghi\u1EC7m thu"), (U "Th\u00F4ng s\u1ED1 Ghi nh\u1EADn Th\u1EF1c t\u1EBF tr\u00EAn M\u00E1y")) `
        -ColWidthsDxa @(3100, 7100) `
        -Rows @(
            @{ Cells = @((U "M\u00E1y t\u00EDnh / Model / M\u00E3 SKU"), "$($sys.Manufacturer) $($sys.Model) | SKU: $($sys.SystemSKU) | Serial: $($sys.SerialNumber)"); Tone = "Accent" }
            @{ Cells = @((U "Vi x\u1EED l\u00FD (CPU)"), "$($cpu.Name) ($($cpu.CoresThreads)) | Max: $($cpu.MaxClockText)"); Tone = "Default" }
            @{ Cells = @((U "Mainboard & H\u1ED7 tr\u1EE3 n\u00E2ng c\u1EA5p"), (U "$($brd.Manufacturer) $($brd.Model) ($($brd.Chipset) - $($brd.StandardSocket)) | RAM t\u1ED1i \u0111a: $($brd.MaxRamSupported)")); Tone = "Default" }
            @{ Cells = @((U "B\u1ED9 nh\u1EDB RAM"), (U "L\u1EAFp \u0111\u1EB7t: $($ram.InstalledText) | Th\u1EF1c nh\u1EADn: $($ram.UsableText) | $($ram.ChannelMode)")); Tone = "Good" }
            @{ Cells = @((U "\u1ED4 c\u1EE9ng l\u01B0u tr\u1EEF"), $diskShort); Tone = "Default" }
            @{ Cells = @((U "Card \u0110\u1ED3 h\u1ECDa (Onboard / R\u1EDDi)"), (U "Onboard: $($gpu.OnboardSummary)`nCard r\u1EDDi: $($gpu.DiscreteSummary)")); Tone = "Default" }
            @{ Cells = @((U "B\u1EA3n quy\u1EC1n Windows & Office"), "Windows: $($lic.WindowsLicense.StatusText) ($($lic.WindowsLicense.Channel))`nOffice: $($lic.OfficeLicense.SuiteName)"); Tone = $lic.WindowsLicense.Tone }
            @{ Cells = @((U "An to\u00E0n Virus / Hack Tools"), $secStatusShort); Tone = $secToneShort }
        )))

    # SECTION I: SYSTEM, BIOS, OS, BATTERY
    [void]$body.Append((New-WordSectionHeadingXml (U "I. TH\u00D4NG TIN \u0110\u1ECANH DANH M\u00C1Y T\u00CDNH, H\u1EC6 \u0110I\u1EC0U H\u00C0NH, BIOS & PIN")))
    $vmTone = "Good"
    if ($sys.IsVirtual) { $vmTone = "Bad" }
    [void]$body.Append((New-WordTableXml `
        -Headers @((U "Thu\u1ED9c t\u00EDnh H\u1EC7 th\u1ED1ng"), (U "Chi ti\u1EBFt Th\u1EF1c t\u1EBF")) `
        -ColWidthsDxa @(3100, 7100) `
        -Rows @(
            @{ Cells = @((U "T\u00EAn m\u00E1y t\u00EDnh (Computer Name)"), $sys.ComputerName); Tone = "Default" }
            @{ Cells = @((U "H\u00E3ng s\u1EA3n xu\u1EA5t (Manufacturer)"), $sys.Manufacturer); Tone = "Accent" }
            @{ Cells = @((U "Model & T\u00EAn m\u00E3 (Family)"), (U "Model: $($sys.Model)  |  D\u00F2ng/T\u00EAn m\u00E3: $($sys.SystemFamily)")); Tone = "Default" }
            @{ Cells = @((U "M\u00E3 m\u00E1y (System SKU)"), $sys.SystemSKU); Tone = "Default" }
            @{ Cells = @((U "S\u1ED1 SerialBIOS & UUID"), "Serial: $($sys.SerialNumber)  |  UUID: $($sys.UUID)"); Tone = "Default" }
            @{ Cells = @((U "Lo\u1EA1i m\u00E1y & B\u1EA3n ch\u1EA5t Ph\u1EA7n c\u1EE9ng"), (U "$($sys.ChassisType)  \u2014  $($sys.MachineNature)")); Tone = $vmTone }
            @{ Cells = @((U "BIOS / UEFI & B\u1EA3o m\u1EADt Kh\u1EDFi \u0111\u1ED9ng"), "$($sys.BiosInfo)`n$($sys.BootAndSecurity)"); Tone = "Default" }
            @{ Cells = @((U "H\u1EC7 \u0111i\u1EC1u h\u00E0nh & Ng\u00E0y c\u00E0i \u0111\u1EB7t"), (U "$($sys.OsFullName)  |  Ng\u00E0y c\u00E0i: $($sys.OsInstallDate)")); Tone = "Default" }
            @{ Cells = @((U "Th\u1EDDi gian ch\u1EA1y & T\u00ECnh tr\u1EA1ng Pin"), "Uptime: $($sys.Uptime)  |  $($sys.BatteryInfo)"); Tone = "Default" }
        )))

    # SECTION II: CPU & MAINBOARD UPGRADE COMPATIBILITY
    [void]$body.Append((New-WordSectionHeadingXml (U "II. VI X\u1EEC L\u00DD (CPU) & BO M\u1EA0CH CH\u1EE6 (MAINBOARD \u2014 H\u1ED6 TR\u1EE2 \u0110\u1EDCI CHIP & RAM)")))
    [void]$body.Append((New-WordTableXml `
        -Headers @((U "Th\u00F4ng s\u1ED1 CPU & Mainboard"), (U "Gi\u00E1 tr\u1ECB \u0110o \u0111\u1EA1c & \u0110\u1ED1i chi\u1EBFu T\u01B0\u01A1ng th\u00EDch Ph\u1EA7n c\u1EE9ng")) `
        -ColWidthsDxa @(3100, 7100) `
        -Rows @(
            @{ Cells = @((U "T\u00EAn Vi x\u1EED l\u00FD (Chip CPU)"), "$($cpu.Name) ($($cpu.Vendor))"); Tone = "Accent" }
            @{ Cells = @((U "S\u1ED1 Nh\u00E2n / S\u1ED1 Lu\u1ED3ng & Socket"), "$($cpu.CoresThreads)  |  Socket: $($cpu.SocketRaw)"); Tone = "Good" }
            @{ Cells = @((U "Xung nh\u1ECBp C\u01A1 b\u1EA3n (Base Clock)"), $cpu.BaseClockText); Tone = "Default" }
            @{ Cells = @((U "Xung nh\u1ECBp Hi\u1EC7n t\u1EA1i (Current)"), $cpu.CurrentClockText); Tone = "Default" }
            @{ Cells = @((U "Xung nh\u1ECBp T\u1ED1i \u0111a (Max Clock)"), $cpu.MaxClockText); Tone = "Accent" }
            @{ Cells = @((U "B\u1ED9 nh\u1EDB \u0111\u1EC7m Cache & \u1EA2o h\u00F3a"), "$($cpu.CacheText)  |  Virtualization: $($cpu.Virtualization)"); Tone = "Default" }
            @{ Cells = @((U "T\u00EAn Mainboard & H\u00E3ng s\u1EA3n xu\u1EA5t"), (U "$($brd.Manufacturer) \u2014 $($brd.Model) (Ver: $($brd.Version) | Serial: $($brd.SerialNumber))")); Tone = "Accent" }
            @{ Cells = @((U "Chipset & Socket Chu\u1EA9n"), "$($brd.Chipset)  |  $($brd.StandardSocket)"); Tone = "Default" }
            @{ Cells = @((U "H\u1ED7 tr\u1EE3 Nh\u1EEFng Chip n\u00E0o / \u0110\u1EDDi m\u1EA5y"), $brd.SupportedCpus); Tone = "Good" }
            @{ Cells = @((U "S\u1ED1 khe c\u1EAFm RAM tr\u00EAn Mainboard"), (U "T\u1ED5ng $($brd.TotalRamSlots) khe (\u0110ang g\u1EAFn: $($brd.UsedRamSlots) khe | C\u00F2n tr\u1ED1ng: $($brd.FreeRamSlots) khe \u2014 Chu\u1EA9n $($brd.RamTypeSupported))")); Tone = "Default" }
            @{ Cells = @((U "H\u1ED7 tr\u1EE3 RAM T\u1ED1i thi\u1EC3u"), $brd.MinRamSupported); Tone = "Default" }
            @{ Cells = @((U "H\u1ED7 tr\u1EE3 RAM T\u1ED1i \u0111a"), $brd.MaxRamSupported); Tone = "Accent" }
            @{ Cells = @((U "C\u00E1c h\u00E3ng RAM t\u01B0\u01A1ng th\u00EDch"), $brd.CompatibleRamVendors); Tone = "Default" }
        )))

    # SECTION III: RAM SUMMARY & PER-SLOT TABLE
    [void]$body.Append((New-WordSectionHeadingXml (U "III. B\u1ED8 NH\u1EDA RAM T\u1ED4NG H\u1EE2P & CHI TI\u1EBET T\u1EEANG KHE (XUNG G\u1ED0C vs XUNG M\u00C1Y \u0110\u1ECCC)")))
    [void]$body.Append((New-WordParagraphXml -Text (U "T\u1ED5ng RAM v\u1EADt l\u00FD l\u1EAFp \u0111\u1EB7t: $($ram.InstalledText)  |  M\u00E1y \u0111\u1ECDc th\u1EF1c t\u1EBF: $($ram.UsableText)  |  K\u00EAnh: $($ram.ChannelMode)") -Bold $true -ColorHex "0F3D5E" -SpaceBefore 40 -SpaceAfter 80))

    $ramTblRows = New-Object System.Collections.Generic.List[object]
    foreach ($st in $ram.Sticks) {
        $rTone = "Good"
        if ($st.ConfiguredSpeedMTs -lt $st.RatedSpeedMTs) { $rTone = "Warn" }
        $ramTblRows.Add(@{
            Cells = @(
                "$($st.Slot)",
                "$($st.Vendor)`nPart: $($st.PartNumber)`nSN: $($st.SerialNumber)",
                "$($st.CapacityText)`n($($st.RamType) - $($st.FormFactor))",
                "$($st.RatedSpeedText)",
                "$($st.ConfiguredSpeedText)`n[$($st.SpeedStatus)]"
            )
            Tone = $rTone
        })
    }
    if ($ramTblRows.Count -eq 0) {
        $ramTblRows.Add(@{ Cells = @("N/A", "N/A", $ram.InstalledText, "N/A", "N/A"); Tone = "Default" })
    }
    [void]$body.Append((New-WordTableXml `
        -Headers @((U "Khe RAM"), (U "H\u00E3ng / M\u00E3 Part / Serial"), (U "Dung l\u01B0\u1EE3ng & Chu\u1EA9n"), (U "Xung g\u1ED1c Thanh RAM"), (U "Xung Th\u1EF1c t\u1EBF M\u00E1y \u0111\u1ECDc")) `
        -ColWidthsDxa @(1300, 2600, 1900, 2000, 2400) `
        -Rows $ramTblRows.ToArray()))

    # SECTION IV: STORAGE PHYSICAL & VOLUMES
    [void]$body.Append((New-WordSectionHeadingXml (U "IV. H\u1EC6 TH\u1ED0NG \u1ED4 C\u1EE8NG V\u1EACT L\u00DD (S.M.A.R.T / GI\u1EDC CH\u1EA0Y) & PH\u00C2N V\u00D9NG")))
    $dRows = New-Object System.Collections.Generic.List[object]
    foreach ($d in $sto.PhysicalDisks) {
        $dt = "Good"
        if (-not $d.IsHealthy) { $dt = "Warn" }
        $dRows.Add(@{
            Cells = @(
                "#$($d.Index) $($d.Model)",
                "$($d.Vendor)`n($($d.Type))",
                "$($d.CapacityText)",
                "SN: $($d.SerialNumber)`nFW: $($d.Firmware)`n$($d.SmartSummary)"
            )
            Tone = $dt
        })
    }
    if ($dRows.Count -gt 0) {
        [void]$body.Append((New-WordTableXml `
            -Headers @((U "T\u00EAn \u1ED4 c\u1EE9ng V\u1EADt l\u00FD"), (U "H\u00E3ng & Chu\u1EA9n"), (U "Dung l\u01B0\u1EE3ng Danh \u0111\u1ECBnh & Th\u1EF1c t\u1EBF"), (U "Serial & S\u1EE9c kh\u1ECFe S.M.A.R.T")) `
            -ColWidthsDxa @(2600, 1800, 2700, 3100) `
            -Rows $dRows.ToArray()))
    }

    # SECTION V: GPU (ONBOARD / SHARE / DISCRETE) & MONITORS
    [void]$body.Append((New-WordSectionHeadingXml (U "V. CARD \u0110\u1ED2 H\u1ECCA (ONBOARD, SHARE RAM & CARD R\u1EDCI) & M\u00C0N H\u00CCNH")))
    $gRows = New-Object System.Collections.Generic.List[object]
    $gRows.Add(@{ Cells = @((U "T\u1ED5ng h\u1EE3p Card Onboard (iGPU)"), $gpu.OnboardSummary); Tone = "Accent" })
    $gRows.Add(@{ Cells = @((U "B\u1ED9 nh\u1EDB \u0110\u1ED3 h\u1ECDa Share t\u1EEB RAM"), $gpu.SharedRamSummary); Tone = "Default" })
    $gRows.Add(@{ Cells = @((U "T\u1ED5ng h\u1EE3p Card \u0110\u1ED3 h\u1ECDa R\u1EDDi (dGPU)"), $gpu.DiscreteSummary); Tone = "Good" })
    foreach ($ga in $gpu.Adapters) {
        $gRows.Add(@{
            Cells = @(
                "GPU #$($ga.Index): $($ga.Name)",
                (U "Lo\u1EA1i: $($ga.Role) | H\u00E3ng: $($ga.Vendor)`nVRAM Ri\u00EAng: $($ga.DedicatedVramText) | Share: $($ga.SharedMemoryText) | T\u1ED5ng: $($ga.TotalGraphicsText)`n\u0110\u1ED9 ph\u00E2n gi\u1EA3i: $($ga.ResolutionAndHz) | Driver: $($ga.DriverVersion)")
            )
            Tone = "Default"
        })
    }
    foreach ($mn in $gpu.Monitors) {
        $gRows.Add(@{
            Cells = @((U "M\u00E0n h\u00ECnh Hi\u1EC3n th\u1ECB (EDID)"), (U "H\u00E3ng: $($mn.Vendor) | Model: $($mn.Model) | Serial: $($mn.Serial) | N\u0103m SX: $($mn.Year)"))
            Tone  = "Default"
        })
    }
    [void]$body.Append((New-WordTableXml -Headers @((U "H\u1EA1ng m\u1EE5c \u0110\u1ED3 h\u1ECDa / M\u00E0n h\u00ECnh"), (U "Th\u00F4ng s\u1ED1 Chi ti\u1EBFt")) -ColWidthsDxa @(3100, 7100) -Rows $gRows.ToArray()))

    # SECTION VI: PERIPHERALS & NETWORK
    [void]$body.Append((New-WordSectionHeadingXml (U "VI. THI\u1EBET B\u1ECA NGO\u1EA0I VI \u0110ANG K\u1EBET N\u1ED0I (B\u00C0N PH\u00CDM, CHU\u1ED8T, LOA, TAI NGHE, M\u1EA0NG)")))
    $pRows = New-Object System.Collections.Generic.List[object]
    foreach ($dv in $per.Devices) {
        $pRows.Add(@{ Cells = @($dv.Category, $dv.Name, $dv.Vendor, $dv.Connection); Tone = "Default" })
    }
    foreach ($nc in $per.NetworkAdapters) {
        $pRows.Add(@{ Cells = @((U "Card M\u1EA1ng LAN/Wi-Fi"), "$($nc.Name) (IP: $($nc.IPv4))", $nc.Vendor, "$($nc.LinkSpeed) | MAC: $($nc.MAC)"); Tone = "Default" })
    }
    if ($pRows.Count -eq 0) {
        $pRows.Add(@{ Cells = @((U "Ngo\u1EA1i vi"), (U "Kh\u00F4ng ghi nh\u1EADn thi\u1EBFt b\u1ECB"), "N/A", "N/A"); Tone = "Default" })
    }
    [void]$body.Append((New-WordTableXml `
        -Headers @((U "Nh\u00F3m Thi\u1EBFt b\u1ECB"), (U "T\u00EAn Thi\u1EBFt b\u1ECB \u0110ang K\u1EBFt n\u1ED1i"), (U "H\u00E3ng S\u1EA3n xu\u1EA5t"), (U "Chu\u1EA9n K\u1EBFt n\u1ED1i / Tr\u1EA1ng th\u00E1i")) `
        -ColWidthsDxa @(2100, 3600, 2200, 2300) `
        -Rows $pRows.ToArray()))

    # SECTION VII: SOFTWARE LICENSES & FULL INVENTORY
    [void]$body.Append((New-WordSectionHeadingXml (U "VII. KI\u1EC2M TO\u00C1N B\u1EA2N QUY\u1EC0N WINDOWS, OFFICE, AUTOCAD, WINRAR, ADOBE, IDM & PH\u1EA6N M\u1EC0M")))
    $lRows = New-Object System.Collections.Generic.List[object]
    $wLic  = $lic.WindowsLicense
    $oLic  = $lic.OfficeLicense
    $lRows.Add(@{
        Cells = @("Windows OS", "$($wLic.ProductName)`n$($wLic.StatusText)", "$($wLic.Channel)`nKey: $($wLic.PartialKey)`n$($wLic.BiosOemKey)`n$($wLic.Assessment)")
        Tone  = $wLic.Tone
    })
    $lRows.Add(@{
        Cells = @("Microsoft Office", $oLic.SuiteName, "$($oLic.StatusText)`n$($oLic.Detail)")
        Tone  = $oLic.Tone
    })
    foreach ($sp in $lic.SpecializedSoftware) {
        $lRows.Add(@{
            Cells = @($sp.Software, $sp.Status, $sp.Detail)
            Tone  = $sp.Tone
        })
    }
    [void]$body.Append((New-WordTableXml `
        -Headers @((U "Ph\u1EA7n m\u1EC1m Tr\u1ECDng t\u00E2m"), (U "Tr\u1EA1ng th\u00E1i B\u1EA3n quy\u1EC1n / K\u00EDch ho\u1EA1t"), (U "Chi ti\u1EBFt K\u1EF9 thu\u1EADt & Ch\u1EEF k\u00FD s\u1ED1")) `
        -ColWidthsDxa @(2300, 3200, 4700) `
        -Rows $lRows.ToArray()))

    [void]$body.Append((New-WordParagraphXml -Text (U "Danh s\u00E1ch To\u00E0n b\u1ED9 Ph\u1EA7n m\u1EC1m \u0110\u00E3 c\u00E0i \u0111\u1EB7t tr\u00EAn M\u00E1y ($($lic.TotalAppsCount) ph\u1EA7n m\u1EC1m \u2014 H\u1EE3p l\u1EC7 ch\u1EEF k\u00FD s\u1ED1: $($lic.SignedAppsCount) | Kh\u00F4ng ch\u1EEF k\u00FD: $($lic.UnsignedAppsCount) | B\u1ECB can thi\u1EC7p/L\u1ED7i ch\u1EEF k\u00FD: $($lic.TamperedAppsCount)):") -Bold $true -ColorHex "0F3D5E" -SpaceBefore 140 -SpaceAfter 60))

    $allAppRows = New-Object System.Collections.Generic.List[object]
    $appNo = 0
    foreach ($ap in $lic.InstalledApps) {
        $appNo++
        $allAppRows.Add(@{
            Cells = @("$appNo. $($ap.Name)", $ap.Version, $ap.Publisher, "$($ap.SignatureLabel)")
            Tone  = $ap.Tone
        })
    }
    if ($allAppRows.Count -gt 0) {
        [void]$body.Append((New-WordTableXml `
            -Headers @((U "T\u00EAn Ph\u1EA7n m\u1EC1m"), (U "Phi\u00EAn b\u1EA3n"), (U "Nh\u00E0 Ph\u00E1t h\u00E0nh"), (U "Tr\u1EA1ng th\u00E1i Ch\u1EEF k\u00FD s\u1ED1 Th\u1EF1c thi")) `
            -ColWidthsDxa @(3500, 1500, 2300, 2900) `
            -Rows $allAppRows.ToArray()))
    }

    # SECTION VIII: SECURITY, VIRUS / HACK TOOLS & CLEANUP COMMANDS
    [void]$body.Append((New-WordSectionHeadingXml (U "VIII. K\u1EBET QU\u1EA2 QU\u00C9T VIRUS, HACK TOOLS, CRACK & H\u01AF\u1EDANG D\u1EAAN D\u1ECCN D\u1EB8P")))
    [void]$body.Append((New-WordParagraphXml -Text (U "Ch\u1EBF \u0111\u1ED9 qu\u00E9t: $($sec.ScanMode) | S\u1ED1 t\u1EC7p th\u1EF1c thi \u0111\u00E3 ki\u1EC3m tra: $($sec.ScannedFiles) | Windows Defender: $($sec.Defender.StatusText)") -FontSizeHalfPt 18 -ColorHex "334155" -SpaceBefore 40 -SpaceAfter 80))

    $sRows = New-Object System.Collections.Generic.List[object]
    if ($sec.Findings.Count -eq 0) {
        $sRows.Add(@{
            Cells = @((U "AN TO\u00C0N"), (U "Kh\u00F4ng ph\u00E1t hi\u1EC7n Virus / Hack Tools"), (U "H\u1EC7 th\u1ED1ng s\u1EA1ch \u2014 Kh\u00F4ng c\u00F3 t\u1EC7p th\u1EF1c thi, ti\u1EBFn tr\u00ECnh ho\u1EB7c kh\u00F3a kh\u1EDFi \u0111\u1ED9ng \u0111\u00E1ng ng\u1EDD."), "N/A")
            Tone  = "Good"
        })
    } else {
        $fNo = 0
        foreach ($f in $sec.Findings) {
            $fNo++
            $ft = "Warn"
            if ($f.Severity -eq "CAO") { $ft = "Bad" }
            $cleanupGuide = "CMD: $($f.CmdCleanup)`nPowerShell: $($f.PsCleanup)"
            if (-not [string]::IsNullOrWhiteSpace($f.ExplorerJump)) {
                $cleanupGuide = "Mo vi tri File: $($f.ExplorerJump)`n$cleanupGuide"
            }
            $sRows.Add(@{
                Cells = @(
                    "#$fNo [$($f.Severity)]",
                    "$($f.Category)`nFile/Vi tri: $($f.TargetPath)",
                    "$($f.Reason)`nSHA256: $($f.Sha256)",
                    $cleanupGuide
                )
                Tone = $ft
            })
        }
    }
    [void]$body.Append((New-WordTableXml `
        -Headers @((U "M\u1EE9c \u0111\u1ED9"), (U "Lo\u1EA1i & \u0110\u01B0\u1EDDng d\u1EABn T\u1EDBi File"), (U "Chi ti\u1EBFt Ph\u00E1t hi\u1EC7n"), (U "H\u01B0\u1EDBng d\u1EABn M\u1EDF File & L\u1EC7nh D\u1ECDn d\u1EB9p")) `
        -ColWidthsDxa @(1300, 2900, 2600, 3400) `
        -Rows $sRows.ToArray()))

    # ACCEPTANCE SIGN-OFF BLOCK
    [void]$body.Append((New-WordParagraphXml -Text "" -SpaceBefore 160 -SpaceAfter 40))
    [void]$body.Append((New-WordTableXml `
        -Headers @((U "\u0110\u1EA0I DI\u1EC6N \u0110\u01A0N V\u1ECA B\u00C0N GIAO / S\u1EEC D\u1EE4NG"), (U "C\u00C1N B\u1ED8 KI\u1EC2M TRA / NGHI\u1EC6M THU K\u1EF8 THU\u1EACT")) `
        -ColWidthsDxa @(5100, 5100) `
        -Rows @(
            @{
                Cells = @(
                    (U "(K\u00FD, ghi r\u00F5 h\u1ECD t\u00EAn)`n`n`n`n"),
                    (U "(K\u00FD, ghi r\u00F5 h\u1ECD t\u00EAn)`n`n`n`nTi\u1EBFn Ph\u1EA1m`nBQLDA \u0110TXD C\u00F4ng tr\u00ECnh N\u00F4ng Nghi\u1EC7p TP \u0110\u1ED3ng Nai")
                )
                Tone = "Default"
            }
        )))

    [void]$body.Append((New-WordParagraphXml -Text $Script:CopyrightText -Align "center" -Bold $true -Italic $true -FontSizeHalfPt 18 -ColorHex "0369A1" -SpaceBefore 140 -SpaceAfter 40))

    # Build OpenXML Package Files
    $contentTypesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
"@

    $rootRelsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"@

    $docRelsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>
"@

    $isoNow = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    $escapedCreator = Escape-XmlText $Script:AuthorOrg
    $escapedTitle   = Escape-XmlText (U "Bi\u00EAn b\u1EA3n Ki\u1EC3m tra & Nghi\u1EC7m thu M\u00E1y t\u00EDnh - $($sys.ComputerName)")

    $coreXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>$escapedTitle</dc:title>
  <dc:creator>$escapedCreator</dc:creator>
  <cp:lastModifiedBy>$escapedCreator</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">$isoNow</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">$isoNow</dcterms:modified>
</cp:coreProperties>
"@

    $appXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Microsoft Office Word</Application>
  <Company>$escapedCreator</Company>
</Properties>
"@

    $stylesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:cs="Segoe UI"/>
        <w:sz w:val="20"/>
        <w:szCs w:val="20"/>
        <w:lang w:val="vi-VN"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
</w:styles>
"@

    $hdrText = Escape-XmlText (U "H\u1ED2 S\u01A0 KI\u1EC2M TRA & NGHI\u1EC6M THU K\u1EF8 THU\u1EACT M\u00C1Y T\u00CDNH \u2014 M\u00C1Y: $($sys.ComputerName)")
    $header1Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr>
      <w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="0284C7"/></w:pBdr>
      <w:jc w:val="right"/>
    </w:pPr>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:cs="Segoe UI"/>
        <w:i/>
        <w:color w:val="64748B"/>
        <w:sz w:val="16"/><w:szCs w:val="16"/>
      </w:rPr>
      <w:t>$hdrText</w:t>
    </w:r>
  </w:p>
</w:hdr>
"@

    $escapedCopy = Escape-XmlText $Script:CopyrightText
    $trangLabel  = Escape-XmlText (U "  |  Trang ")
    $footer1Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr>
      <w:pBdr><w:top w:val="single" w:sz="6" w:space="4" w:color="CBD5E1"/></w:pBdr>
      <w:jc w:val="center"/>
    </w:pPr>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:cs="Segoe UI"/>
        <w:b/>
        <w:color w:val="0F3D5E"/>
        <w:sz w:val="17"/><w:szCs w:val="17"/>
      </w:rPr>
      <w:t xml:space="preserve">$escapedCopy</w:t>
    </w:r>
    <w:r>
      <w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr>
      <w:t xml:space="preserve">$trangLabel</w:t>
    </w:r>
    <w:fldSimple w:instr=" PAGE "/>
    <w:r>
      <w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr>
      <w:t xml:space="preserve"> / </w:t>
    </w:r>
    <w:fldSimple w:instr=" NUMPAGES "/>
  </w:p>
</w:ftr>
"@

    $documentXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
$($body.ToString())
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId2"/>
      <w:footerReference w:type="default" r:id="rId3"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1080" w:right="850" w:bottom="1080" w:left="850" w:header="540" w:footer="540" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>
"@

    $fsOut = [System.IO.File]::Open($TargetFilePath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::ReadWrite)
    $zip   = New-Object System.IO.Compression.ZipArchive($fsOut, [System.IO.Compression.ZipArchiveMode]::Create, $false)
    try {
        Write-ZipEntryUtf8 -Archive $zip -EntryPath "[Content_Types].xml"          -XmlContent $contentTypesXml
        Write-ZipEntryUtf8 -Archive $zip -EntryPath "_rels/.rels"                  -XmlContent $rootRelsXml
        Write-ZipEntryUtf8 -Archive $zip -EntryPath "docProps/core.xml"            -XmlContent $coreXml
        Write-ZipEntryUtf8 -Archive $zip -EntryPath "docProps/app.xml"             -XmlContent $appXml
        Write-ZipEntryUtf8 -Archive $zip -EntryPath "word/_rels/document.xml.rels" -XmlContent $docRelsXml
        Write-ZipEntryUtf8 -Archive $zip -EntryPath "word/styles.xml"              -XmlContent $stylesXml
        Write-ZipEntryUtf8 -Archive $zip -EntryPath "word/header1.xml"             -XmlContent $header1Xml
        Write-ZipEntryUtf8 -Archive $zip -EntryPath "word/footer1.xml"             -XmlContent $footer1Xml
        Write-ZipEntryUtf8 -Archive $zip -EntryPath "word/document.xml"            -XmlContent $documentXml
    } finally {
        $zip.Dispose()
        $fsOut.Dispose()
    }

    $Script:AuditCache.LastWordPath = $TargetFilePath
    Write-Host ""
    Write-Host (U "  [OK] \u0110\u00C3 XU\u1EA4T BI\u00CAN B\u1EA2N NGHI\u1EC6M THU MICROSOFT WORD (.DOCX) TH\u00C0NH C\u00D4NG!") -ForegroundColor Green
    Write-Host (U "       \u0110\u01B0\u1EDDng d\u1EABn File Word: $TargetFilePath") -ForegroundColor Cyan
    Write-Host (U "       B\u1EA3n quy\u1EC1n nh\u00FAng    : $($Script:CopyrightText)") -ForegroundColor Yellow

    if ($AutoOpen -and $Script:IsWindowsOs -and (Test-Path -LiteralPath $TargetFilePath)) {
        try {
            Start-Process -FilePath $TargetFilePath | Out-Null
        } catch {
            Write-Host (U "      [*] M\u00E1y ch\u01B0a c\u00E0i \u1EE9ng d\u1EE5ng m\u1EDF .docx tr\u1EF1c ti\u1EBFp \u2014 c\u00F3 th\u1EC3 ch\u00E9p file sang m\u00E1y c\u00F3 Word \u0111\u1EC3 xem ngay.") -ForegroundColor Gray
        }
    }

    return $TargetFilePath
}

# ---------------------------------------------------------------------------
# 10b. SOFTWARE CLEAN UNINSTALLER (MENU [9]) - SAFETY-LOCKED, ADMIN, Y/N CONFIRMED
#      Rules: global deny-list > category regex; preview + red warning + Y/N
#      (+ second confirmation "XOA" for Windows.old / Windows components);
#      drivers are NEVER removed; user data folders are NEVER touched.
# ---------------------------------------------------------------------------
$Script:UninstallExecCount = 0

$Script:UninstallProtectedRegex = '(?i)(Visual C\+\+|Redistributable|\.NET|WebView2|Windows Defender|Microsoft Defender|Windows Security|DirectX|Windows SDK|Software Development Kit|Microsoft Store|Update Health Tools|PowerShell|Windows Driver Package|Graphics Driver|Display Driver|Audio Driver|HD Audio|Chipset|Network Driver|LAN Driver|Wi-?Fi|Wireless|Bluetooth|Ethernet|Realtek|PhysX|Management Engine|Rapid Storage|Optane|Serial IO|Thunderbolt|Touchpad|Synaptics|Card Reader|Hotkey|ATK Package|System Event Utility|Firmware|BIOS|Runtime)'

$Script:UninstallSharedVendorRegex = '(?i)^(Common Files|Microsoft|Microsoft Shared|Windows.*|WindowsApps|ModifiableWindowsApps|Internet Explorer|Reference Assemblies|dotnet|PackageManagement|WindowsPowerShell|Uninstall Information|Package Cache|Microsoft Office.*|Microsoft OneDrive|Adobe|Autodesk|Intel|NVIDIA|NVIDIA Corporation|ASUS|ASUSTeK|MSI|Dell|HP|Hewlett-Packard|Lenovo|Gigabyte|Acer|Realtek|Foxit Software|ABBYY|Nitro|Tracker Software|McAfee|Norton.*|Kaspersky Lab|ESET|AVAST Software|Avast Software|AVG|Bitdefender)$'

$Script:AutodeskSharedRegex = '(?i)^Autodesk (Genuine Service|Single Sign On Component|Material Library|Advanced Material Library|Licensing|Access|Identity Manager|Desktop App|Save to Web and Mobile|App Manager|Featured Apps)'

function Get-UninstallCategoryDefinitions {
    $defs = @(
        [pscustomobject]@{ Id = 1; Kind = "Apps"; Title = (U "AutoCAD (t\u1EA5t c\u1EA3 phi\u00EAn b\u1EA3n: AutoCAD, LT, g\u00F3i ng\u00F4n ng\u1EEF, th\u00E0nh ph\u1EA7n d\u00F9ng chung)")
            Include = '(?i)\bAutoCAD\b'; Publisher = '(?i)Autodesk'; Exclude = '' }
        [pscustomobject]@{ Id = 2; Kind = "Apps"; Title = (U "Adobe Photoshop (t\u1EA5t c\u1EA3 phi\u00EAn b\u1EA3n)")
            Include = '(?i)Photoshop'; Publisher = '(?i)Adobe'; Exclude = '' }
        [pscustomobject]@{ Id = 3; Kind = "Apps"; Title = (U "Microsoft Office (t\u1EA5t c\u1EA3 phi\u00EAn b\u1EA3n 2007-2024, Microsoft 365, Visio, Project)")
            Include = '(?i)^(Microsoft (Office|365|Visio|Project|OneNote|Access|Excel|Word|PowerPoint|Outlook|Publisher)\b|Office 16 Click-to-Run)'
            Publisher = '(?i)Microsoft'; Exclude = '(?i)(Proofing|Language Pack|MUI|Shared|Access database engine|Deployment Tool|Extensibility|Licensing Component|Localization|Interop|Redistributable|Web Components|Connector)' }
        [pscustomobject]@{ Id = 4; Kind = "Apps"; Title = (U "Ph\u1EA7n m\u1EC1m PDF (Foxit, Adobe Acrobat/Reader, ABBYY, Nitro, PDF-XChange, PDF24...)")
            Include = '(?i)(Foxit|Adobe Acrobat|Acrobat Reader|Adobe Reader|ABBYY\s+(FineReader|PDF)|Nitro (PDF|Pro)|PDF-XChange|PDFelement|Sumatra ?PDF|Soda PDF|PDF24|PDFsam|Bluebeam|Solid PDF)'
            Publisher = ''; Exclude = '(?i)(Printer Driver|Print Driver)' }
        [pscustomobject]@{ Id = 5; Kind = "WindowsOld"; Title = (U "Th\u01B0 m\u1EE5c Windows.old (b\u1EA3n Windows c\u0169 c\u00F2n l\u1EA1i sau khi n\u00E2ng c\u1EA5p)")
            Include = ''; Publisher = ''; Exclude = '' }
        [pscustomobject]@{ Id = 6; Kind = "Apps"; Title = (U "B\u1ED9 Adobe Creative Cloud (Illustrator, Premiere, After Effects, InDesign... + CC Desktop)")
            Include = '(?i)^Adobe (Creative Cloud|Photoshop|Illustrator|Premiere|After Effects|InDesign|InCopy|Lightroom|Media Encoder|Audition|Animate|Dreamweaver|XD|Bridge|Character Animator|Dimension|Substance|Fresco|Prelude|Genuine Service)'
            Publisher = '(?i)Adobe'; Exclude = '(?i)(Acrobat|Reader)' }
        [pscustomobject]@{ Id = 7; Kind = "Apps"; Title = (U "Ph\u1EA7n m\u1EC1m di\u1EC7t virus b\u00EAn th\u1EE9 ba (McAfee, Norton, Kaspersky, Avast, AVG, ESET...)")
            Include = '(?i)(McAfee|Norton|Kaspersky|Avast|\bAVG\b|Avira|\bESET\b|Bitdefender|Trend Micro|Sophos|Malwarebytes|\bBkav\s+(Pro|Home|Endpoint|Internet Security|Antivirus|Enterprise)\b|CMC (Antivirus|Internet Security)|Panda (Dome|Free Antivirus|Security)|Webroot|Comodo|360 Total Security|ZoneAlarm|Total ?AV|F-Secure|G DATA)'
            Publisher = ''; Exclude = '(?i)(Browser|Comodo (Dragon|IceDragon)|\bBkav\s*CA\b|Token|Signer|eHoaDon|eInvoice|eContract|Tvan|IVAN)' }
        [pscustomobject]@{ Id = 8; Kind = "Apps"; Title = (U "Ti\u1EC7n \u00EDch h\u00E3ng ph\u1EA7n c\u1EE9ng (Armoury Crate, MSI Center, Intel DSA, GeForce Experience...) - GI\u1EEE NGUY\u00CAN DRIVER")
            Include = '(?i)(Armoury Crate|ASUS (Aura|AI Suite|GPU Tweak|Live Update|Business Manager|Product Register|Framework Service)|ROG Live Service|AURA Lighting|MSI (Center|Dragon Center|Live Update|Mystic Light|Afterburner)|Dragon Center|Intel.*Driver (&|and) Support Assistant|Intel.*Computing Improvement|Intel.*Unison|NVIDIA GeForce Experience|^NVIDIA App\b|NVIDIA FrameView|Lenovo (Vantage|Now)|Dell (SupportAssist|Digital Delivery|Optimizer)|HP (Support Assistant|Documentation|JumpStart)|GIGABYTE (Control Center|App Center)|RGB Fusion|Acer (Care Center|Jumpstart))'
            Publisher = ''; Exclude = '' }
        [pscustomobject]@{ Id = 9; Kind = "WinComponents"; Title = (U "Th\u00E0nh ph\u1EA7n t\u00EDch h\u1EE3p s\u00E2u c\u1EE7a Windows (Microsoft Edge, Copilot, OneDrive)")
            Include = ''; Publisher = ''; Exclude = '' }
    )
    return $defs
}

function New-UninstallEntry {
    param(
        [string]$Name = "", [string]$Version = "", [string]$Publisher = "",
        [string]$UninstallString = "", [string]$QuietUninstallString = "",
        [string]$KeyName = "", [string]$RegistryPath = "", [int64]$WindowsInstaller = 0,
        [string]$InstallLocation = "", [int64]$SystemComponent = 0, [string]$ParentKeyName = ""
    )
    return [pscustomobject]@{
        Name = $Name; Version = $Version; Publisher = $Publisher
        UninstallString = $UninstallString; QuietUninstallString = $QuietUninstallString
        KeyName = $KeyName; RegistryPath = $RegistryPath; WindowsInstaller = $WindowsInstaller
        InstallLocation = $InstallLocation; SystemComponent = $SystemComponent; ParentKeyName = $ParentKeyName
    }
}

function Get-UninstallRegistryEntries {
    $list = New-Object System.Collections.ArrayList
    if (-not $Script:IsWindowsOs) { return @() }
    $subPath = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'
    $sources = @(
        @{ Hive = [Microsoft.Win32.RegistryHive]::LocalMachine; View = [Microsoft.Win32.RegistryView]::Registry64; Tag = "HKLM64" },
        @{ Hive = [Microsoft.Win32.RegistryHive]::LocalMachine; View = [Microsoft.Win32.RegistryView]::Registry32; Tag = "HKLM32" },
        @{ Hive = [Microsoft.Win32.RegistryHive]::CurrentUser;  View = [Microsoft.Win32.RegistryView]::Default;    Tag = "HKCU" }
    )
    foreach ($src in $sources) {
        $base = $null
        $root = $null
        try {
            $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($src.Hive, $src.View)
            $root = $base.OpenSubKey($subPath)
            if ($null -eq $root) { continue }
            foreach ($kn in $root.GetSubKeyNames()) {
                $k = $null
                try {
                    $k = $root.OpenSubKey($kn)
                    if ($null -eq $k) { continue }
                    $name = [string]$k.GetValue("DisplayName", "")
                    if ([string]::IsNullOrWhiteSpace($name)) { continue }
                    $ver = [string]$k.GetValue("DisplayVersion", "")
                    $e = New-UninstallEntry -Name $name.Trim() -Version $ver.Trim() `
                        -Publisher ([string]$k.GetValue("Publisher", "")) `
                        -UninstallString ([string]$k.GetValue("UninstallString", "")) `
                        -QuietUninstallString ([string]$k.GetValue("QuietUninstallString", "")) `
                        -KeyName $kn -RegistryPath ($src.Tag + "\" + $kn) `
                        -WindowsInstaller (To-Int64 $k.GetValue("WindowsInstaller", 0) 0) `
                        -InstallLocation ([string]$k.GetValue("InstallLocation", "")) `
                        -SystemComponent (To-Int64 $k.GetValue("SystemComponent", 0) 0) `
                        -ParentKeyName ([string]$k.GetValue("ParentKeyName", ""))
                    [void]$list.Add($e)
                } catch {
                } finally {
                    if ($null -ne $k) { $k.Close() }
                }
            }
        } catch {
        } finally {
            if ($null -ne $root) { $root.Close() }
            if ($null -ne $base) { $base.Close() }
        }
    }
    return @($list)
}

function Test-ProtectedSoftware {
    param([AllowNull()][string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return $true }
    return ($Name -match $Script:UninstallProtectedRegex)
}

function Test-UninstallEntryUsable {
    param($Entry)
    if ([string]::IsNullOrWhiteSpace($Entry.Name)) { return $false }
    if ($Entry.SystemComponent -eq 1) { return $false }
    if (-not [string]::IsNullOrWhiteSpace($Entry.ParentKeyName)) { return $false }
    if ($Entry.Name -match '\bKB\d{6,}\b') { return $false }
    if ([string]::IsNullOrWhiteSpace($Entry.UninstallString) -and [string]::IsNullOrWhiteSpace($Entry.QuietUninstallString)) { return $false }
    return $true
}

function Test-UninstallEntryMatch {
    param($Entry, $Category)
    if ($Category.Kind -ne "Apps") { return $false }
    if (-not (Test-UninstallEntryUsable $Entry)) { return $false }
    if (Test-ProtectedSoftware $Entry.Name) { return $false }
    if ($Entry.Name -notmatch $Category.Include) { return $false }
    if (-not [string]::IsNullOrWhiteSpace($Category.Publisher) -and ([string]$Entry.Publisher) -notmatch $Category.Publisher) { return $false }
    if (-not [string]::IsNullOrWhiteSpace($Category.Exclude) -and $Entry.Name -match $Category.Exclude) { return $false }
    return $true
}

function Get-UninstallCandidates {
    param([AllowEmptyCollection()][array]$Entries = @(), [int]$CategoryId)
    $cat = @(Get-UninstallCategoryDefinitions | Where-Object { $_.Id -eq $CategoryId })
    if ($cat.Count -eq 0 -or $null -eq $Entries) { return @() }
    $c = $cat[0]
    $hits = New-Object System.Collections.ArrayList
    $seenNv = @{}
    foreach ($e in $Entries) {
        if (Test-UninstallEntryMatch $e $c) {
            $nv = ($e.Name + "|" + $e.Version).ToLowerInvariant()
            if (-not $seenNv.ContainsKey($nv)) { $seenNv[$nv] = $true; [void]$hits.Add($e) }
        }
    }
    if ($CategoryId -eq 1 -and $hits.Count -gt 0) {
        # Autodesk shared components: only when AutoCAD is present AND NO other Autodesk product remains
        $others = @($Entries | Where-Object {
            (Test-UninstallEntryUsable $_) -and
            (([string]$_.Publisher -match '(?i)Autodesk') -or ($_.Name -match '(?i)\b(Autodesk|Revit|3ds Max|Inventor|Maya|Navisworks|Civil 3D|InfraWorks|Vault|DWG TrueView|Design Review|ReCap)\b')) -and
            ($_.Name -notmatch '(?i)\bAutoCAD\b') -and ($_.Name -notmatch $Script:AutodeskSharedRegex)
        })
        if ($others.Count -eq 0) {
            foreach ($e in $Entries) {
                if ((Test-UninstallEntryUsable $e) -and ($e.Name -match $Script:AutodeskSharedRegex) -and (-not (Test-ProtectedSoftware $e.Name))) {
                    $nv = ($e.Name + "|" + $e.Version).ToLowerInvariant()
                    if (-not $seenNv.ContainsKey($nv)) { $seenNv[$nv] = $true; [void]$hits.Add($e) }
                }
            }
        }
    }
    # Order: language packs first, main products, then shared parts / Creative Cloud desktop last
    $sorted = @($hits | Sort-Object -Property @{ Expression = {
        if ($_.Name -match '(?i)Language Pack') { 0 }
        elseif (($_.Name -match $Script:AutodeskSharedRegex) -or ($_.Name -match '(?i)^Adobe (Creative Cloud|Genuine Service)')) { 2 }
        else { 1 }
    } }, @{ Expression = { $_.Name } })
    return $sorted
}

function Split-UninstallCommandLine {
    param([AllowNull()][string]$CommandLine)
    $res = [pscustomobject]@{ FilePath = ""; Arguments = "" }
    if ([string]::IsNullOrWhiteSpace($CommandLine)) { return $res }
    $cl = [Environment]::ExpandEnvironmentVariables($CommandLine.Trim())
    if ($cl.StartsWith('"')) {
        $end = $cl.IndexOf('"', 1)
        if ($end -gt 1) {
            $res.FilePath = $cl.Substring(1, $end - 1)
            $res.Arguments = $cl.Substring($end + 1).Trim()
            return $res
        }
    }
    $first = [regex]::Match($cl, '^([A-Za-z0-9_\-]+(\.exe)?)(\s+(.*))?$')
    if ($first.Success) {
        $res.FilePath = $first.Groups[1].Value
        $res.Arguments = $first.Groups[4].Value.Trim()
        return $res
    }
    $m = [regex]::Match($cl, '^(.+?\.(exe|cmd|bat))(\s+(.*))?$', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    if ($m.Success) {
        $res.FilePath = $m.Groups[1].Value.Trim()
        $res.Arguments = $m.Groups[4].Value.Trim()
        return $res
    }
    $res.FilePath = $cl
    return $res
}

function New-UninstallCommand {
    param($Entry)
    $cmd = [pscustomobject]@{ FilePath = ""; Arguments = ""; Method = "Interactive"; Silent = $false; OfficeProductId = "" }
    $us = [string]$Entry.UninstallString
    $qs = [string]$Entry.QuietUninstallString
    $split = Split-UninstallCommandLine $us
    $leaf = ""
    if (-not [string]::IsNullOrWhiteSpace($split.FilePath)) {
        $leaf = [regex]::Match($split.FilePath, '[^\\/]+$').Value
    }
    $guidRx = '\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}'

    if ($us -match '(?i)OfficeClickToRun\.exe') {
        $cmd.FilePath = $split.FilePath
        $cmd.Arguments = ($split.Arguments + " DisplayLevel=False").Trim()
        $cmd.Method = "OfficeC2R"; $cmd.Silent = $true
        return $cmd
    }
    $offMsi = [regex]::Match($us, '(?i)Office Setup Controller\\setup\.exe"?\s+/uninstall\s+([A-Za-z0-9\.]+)')
    if ($offMsi.Success) {
        $cmd.FilePath = $split.FilePath
        $cmd.Arguments = ($split.Arguments + ' /config "{CONFIG}"').Trim()
        $cmd.OfficeProductId = $offMsi.Groups[1].Value
        $cmd.Method = "OfficeMsiSetup"; $cmd.Silent = $true
        return $cmd
    }
    if ($split.FilePath -match '(?i)\\AdODIS\\.*Installer\.exe$') {
        $cmd.FilePath = $split.FilePath
        $a = $split.Arguments
        if ($a -notmatch '(^|\s)-q(\s|$)') { $a = ("-q " + $a).Trim() }
        $cmd.Arguments = $a
        $cmd.Method = "AutodeskODIS"; $cmd.Silent = $true
        return $cmd
    }
    if (-not [string]::IsNullOrWhiteSpace($qs)) {
        $qsplit = Split-UninstallCommandLine $qs
        $cmd.FilePath = $qsplit.FilePath
        $cmd.Arguments = $qsplit.Arguments
        $cmd.Method = "QuietUninstallString"; $cmd.Silent = $true
        return $cmd
    }
    if ($split.FilePath -match '(?i)\\HDBox\\Uninstaller\.exe$') {
        $sap  = [regex]::Match($us, '(?i)--sapCode=([A-Za-z0-9]+)').Groups[1].Value
        $ver  = [regex]::Match($us, '(?i)--baseVersion=([0-9\.]+)').Groups[1].Value
        if ([string]::IsNullOrWhiteSpace($ver)) {
            $pv = [regex]::Match($us, '(?i)--productVersion=([0-9]+)').Groups[1].Value
            if (-not [string]::IsNullOrWhiteSpace($pv)) { $ver = $pv + ".0" }
        }
        $plat = [regex]::Match($us, '(?i)--(productPlatform|platform)=([A-Za-z0-9]+)').Groups[2].Value
        if ([string]::IsNullOrWhiteSpace($plat)) { $plat = "win64" }
        $cmd.FilePath = $split.FilePath
        if (-not [string]::IsNullOrWhiteSpace($sap) -and -not [string]::IsNullOrWhiteSpace($ver)) {
            $cmd.Arguments = "--uninstall=1 --sapCode=$sap --baseVersion=$ver --platform=$plat --deleteUserPreferences=false"
            $cmd.Method = "AdobeHDBox"; $cmd.Silent = $true
        } else {
            $cmd.Arguments = $split.Arguments
        }
        return $cmd
    }
    if (($Entry.WindowsInstaller -eq 1) -or ($us -match '(?i)msiexec')) {
        $g = [regex]::Match([string]$Entry.KeyName, ('^' + $guidRx + '$'))
        if (-not $g.Success) { $g = [regex]::Match($us, $guidRx) }
        if ($g.Success) {
            $cmd.FilePath = "msiexec.exe"
            $cmd.Arguments = "/x " + $g.Value + " /qn /norestart"
            $cmd.Method = "MSI"; $cmd.Silent = $true
            return $cmd
        }
    }
    if ($leaf -match '(?i)^unins\d{3}\.exe$') {
        $cmd.FilePath = $split.FilePath
        $cmd.Arguments = ($split.Arguments + " /VERYSILENT /SUPPRESSMSGBOXES /NORESTART").Trim()
        $cmd.Method = "InnoSetup"; $cmd.Silent = $true
        return $cmd
    }
    if ($leaf -match '(?i)^(uninst|uninstall|uninstaller)\.exe$') {
        $cmd.FilePath = $split.FilePath
        $a = $split.Arguments
        if ($a -notmatch '(?i)(^|\s)/S(\s|$)') { $a = ($a + " /S").Trim() }
        $cmd.Arguments = $a
        $cmd.Method = "NSIS"; $cmd.Silent = $true
        return $cmd
    }
    $cmd.FilePath = $split.FilePath
    $cmd.Arguments = $split.Arguments
    if ([string]::IsNullOrWhiteSpace($cmd.FilePath)) { $cmd.Method = "None" }
    return $cmd
}

function ConvertTo-NormalizedWinPath {
    param([AllowNull()][string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return "" }
    $p = $Path.Trim().Trim('"').Replace('/', '\')
    $p = [regex]::Replace($p, '^(\\\\\?\\|\\\?\?\\)', '')
    $prefix = ""
    if ($p -match '^[A-Za-z]:') { $prefix = $p.Substring(0, 2).ToUpperInvariant(); $p = $p.Substring(2) }
    $stack = New-Object System.Collections.ArrayList
    foreach ($rawSeg in $p.Split('\')) {
        $seg = $rawSeg
        if ($seg -ne "..") { $seg = $seg.TrimEnd('.', ' ') }
        if ($seg -eq "" -or $seg -eq ".") { continue }
        if ($seg -eq "..") {
            if ($stack.Count -gt 0) { $stack.RemoveAt($stack.Count - 1) }
            continue
        }
        [void]$stack.Add($seg)
    }
    return ($prefix + "\" + (@($stack) -join "\")).TrimEnd('\')
}

function Test-PathIsUnderOrEqual {
    param([string]$Child, [string]$Parent)
    $c = (ConvertTo-NormalizedWinPath $Child).ToLowerInvariant()
    $p = (ConvertTo-NormalizedWinPath $Parent).ToLowerInvariant()
    if ([string]::IsNullOrEmpty($c) -or [string]::IsNullOrEmpty($p)) { return $false }
    return (($c -eq $p) -or $c.StartsWith($p + "\"))
}

function Test-SafeWindowsOldPath {
    param([string]$Path, [string]$SystemDrive, [string]$SystemRoot)
    if ([string]::IsNullOrWhiteSpace($Path) -or [string]::IsNullOrWhiteSpace($SystemDrive)) { return $false }
    $n = ConvertTo-NormalizedWinPath $Path
    $expected = ConvertTo-NormalizedWinPath ($SystemDrive.TrimEnd('\') + "\Windows.old")
    if ($n.ToLowerInvariant() -ne $expected.ToLowerInvariant()) { return $false }
    if (-not [string]::IsNullOrWhiteSpace($SystemRoot)) {
        if (Test-PathIsUnderOrEqual $n $SystemRoot) { return $false }
        if (Test-PathIsUnderOrEqual $SystemRoot $n) { return $false }
    }
    return $true
}

function Test-SafeLeftoverPath {
    param(
        [string]$Path,
        [AllowEmptyCollection()][string[]]$AllowedRoots = @(),
        [AllowEmptyCollection()][string[]]$ProtectedPaths = @()
    )
    if ([string]::IsNullOrWhiteSpace($Path) -or $Path -match '[~*?"<>|]') { return $false }
    $n = ConvertTo-NormalizedWinPath $Path
    if ([string]::IsNullOrEmpty($n) -or $n.Length -le 3) { return $false }
    $rootHit = ""
    foreach ($r in $AllowedRoots) {
        if ([string]::IsNullOrWhiteSpace($r)) { continue }
        $rn = ConvertTo-NormalizedWinPath $r
        if ($n.ToLowerInvariant().StartsWith($rn.ToLowerInvariant() + "\")) { $rootHit = $rn; break }
    }
    if ([string]::IsNullOrEmpty($rootHit)) { return $false }
    $rel = @($n.Substring($rootHit.Length).Trim('\').Split('\') | Where-Object { $_ -ne "" })
    if ($rel.Count -eq 0) { return $false }
    if ($rel.Count -eq 1 -and $rel[0] -match $Script:UninstallSharedVendorRegex) { return $false }
    foreach ($pp in $ProtectedPaths) {
        if ([string]::IsNullOrWhiteSpace($pp)) { continue }
        if ((Test-PathIsUnderOrEqual $n $pp) -or (Test-PathIsUnderOrEqual $pp $n)) { return $false }
    }
    return $true
}

function Get-UninstallProtectedPaths {
    $list = New-Object System.Collections.ArrayList
    $cands = @(
        $env:SystemRoot, $env:OneDrive, $env:OneDriveConsumer, $env:OneDriveCommercial,
        [Environment]::GetFolderPath("Desktop"), [Environment]::GetFolderPath("MyDocuments"),
        [Environment]::GetFolderPath("MyPictures"), [Environment]::GetFolderPath("MyVideos"),
        [Environment]::GetFolderPath("MyMusic")
    )
    foreach ($c in $cands) { if (-not [string]::IsNullOrWhiteSpace($c)) { [void]$list.Add($c) } }
    if (-not [string]::IsNullOrWhiteSpace($env:USERPROFILE)) {
        foreach ($sub in @("Downloads", "OneDrive")) { [void]$list.Add((Join-Path $env:USERPROFILE $sub)) }
    }
    foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if ([string]::IsNullOrWhiteSpace($pf)) { continue }
        foreach ($sub in @("Common Files", "WindowsApps", "Windows Defender", "Microsoft\EdgeWebView")) {
            [void]$list.Add((Join-Path $pf $sub))
        }
    }
    foreach ($ad in @($env:ProgramData, $env:APPDATA, $env:LOCALAPPDATA)) {
        if (-not [string]::IsNullOrWhiteSpace($ad)) { [void]$list.Add((Join-Path $ad "Microsoft")) }
    }
    return @($list)
}

function ConvertTo-SelectionList {
    param([AllowNull()][string]$Text, [int]$Max = 9)
    $out = New-Object System.Collections.ArrayList
    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }
    foreach ($tok in ($Text -split '[,;\s]+')) {
        $v = 0
        if ([int]::TryParse($tok.Trim(), [ref]$v)) {
            if ($v -ge 1 -and $v -le $Max -and -not $out.Contains($v)) { [void]$out.Add($v) }
        }
    }
    return @($out | Sort-Object)
}

function Test-UninstallConfirmation {
    param([AllowNull()][string]$FirstAnswer, [AllowNull()][string]$SecondAnswer, [bool]$NeedSecond = $false)
    if ([string]::IsNullOrWhiteSpace($FirstAnswer)) { return $false }
    if ($FirstAnswer.Trim() -notmatch '^(?i)(Y|YES|CO)$') { return $false }
    if ($NeedSecond) {
        if ([string]::IsNullOrWhiteSpace($SecondAnswer)) { return $false }
        if ($SecondAnswer.Trim().ToUpperInvariant() -ne "XOA") { return $false }
    }
    return $true
}

function New-UninstallPlanItem {
    param([int]$CategoryId, [string]$Kind, [string]$Name, [string]$Version = "", $Command = $null, $Entry = $null, $Extra = $null)
    return [pscustomobject]@{
        CategoryId = $CategoryId; Kind = $Kind; Name = $Name; Version = $Version
        Command = $Command; Entry = $Entry; Extra = $Extra
    }
}

function Get-WindowsComponentTargets {
    param([AllowEmptyCollection()][array]$Entries = @())
    $t = [pscustomobject]@{ EdgeFile = ""; EdgeArgs = ""; CopilotPackages = @(); OneDriveFile = ""; OneDriveArgs = "" }
    if (-not $Script:IsWindowsOs) { return $t }
    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
      try {
        $edgeEntry = @($Entries | Where-Object { $_.Name -eq "Microsoft Edge" -and -not [string]::IsNullOrWhiteSpace($_.UninstallString) })
        if ($edgeEntry.Count -gt 0) {
            $sp = Split-UninstallCommandLine $edgeEntry[0].UninstallString
            if ((-not [string]::IsNullOrWhiteSpace($sp.FilePath)) -and (Test-Path -ErrorAction SilentlyContinue -LiteralPath $sp.FilePath)) {
                $t.EdgeFile = $sp.FilePath
                $t.EdgeArgs = $sp.Arguments
            }
        }
        if ([string]::IsNullOrWhiteSpace($t.EdgeFile)) {
            foreach ($pf in @(${env:ProgramFiles(x86)}, $env:ProgramFiles)) {
                if ([string]::IsNullOrWhiteSpace($pf)) { continue }
                $appDir = Join-Path $pf "Microsoft\Edge\Application"
                if (-not (Test-Path -ErrorAction SilentlyContinue -LiteralPath $appDir)) { continue }
                foreach ($d in @(Get-ChildItem -LiteralPath $appDir -Directory 2>$null)) {
                    $s = Join-Path $d.FullName "Installer\setup.exe"
                    if (Test-Path -ErrorAction SilentlyContinue -LiteralPath $s) {
                        $t.EdgeFile = $s
                        $t.EdgeArgs = "--uninstall --msedge --channel=stable --system-level --verbose-logging"
                        break
                    }
                }
                if (-not [string]::IsNullOrWhiteSpace($t.EdgeFile)) { break }
            }
        }
        if ((-not [string]::IsNullOrWhiteSpace($t.EdgeFile)) -and ($t.EdgeArgs -notmatch '--force-uninstall')) {
            $t.EdgeArgs = ($t.EdgeArgs + " --force-uninstall").Trim()
        }
      } catch {
      }
      try {
        if (Get-Command Get-AppxPackage -ErrorAction SilentlyContinue) {
            $pk = @(Get-AppxPackage -AllUsers -WarningAction SilentlyContinue 2>$null | Where-Object {
                $_.Name -match '^(Microsoft\.Copilot|Microsoft\.Windows\.Ai\.Copilot)'
            } | ForEach-Object { $_.PackageFullName })
            $t.CopilotPackages = @($pk | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
        }
      } catch {
      }

        $odEntry = @($Entries | Where-Object { $_.Name -match '^Microsoft OneDrive$' -and -not [string]::IsNullOrWhiteSpace($_.UninstallString) })
        if ($odEntry.Count -gt 0) {
            $sp2 = Split-UninstallCommandLine $odEntry[0].UninstallString
            if ((-not [string]::IsNullOrWhiteSpace($sp2.FilePath)) -and (Test-Path -ErrorAction SilentlyContinue -LiteralPath $sp2.FilePath)) {
                $t.OneDriveFile = $sp2.FilePath
                $t.OneDriveArgs = $sp2.Arguments
                if ($t.OneDriveArgs -notmatch '(?i)/uninstall') { $t.OneDriveArgs = ($t.OneDriveArgs + " /uninstall").Trim() }
            }
        }
        if ([string]::IsNullOrWhiteSpace($t.OneDriveFile)) {
            $hasOd = $false
            foreach ($odExe in @((Join-Path ([string]$env:LOCALAPPDATA) "Microsoft\OneDrive\OneDrive.exe"),
                                 (Join-Path ([string]$env:ProgramFiles) "Microsoft OneDrive\OneDrive.exe"))) {
                if (Test-Path -ErrorAction SilentlyContinue -LiteralPath $odExe) { $hasOd = $true }
            }
            if ($hasOd) {
                foreach ($setupExe in @((Join-Path ([string]$env:SystemRoot) "SysWOW64\OneDriveSetup.exe"),
                                        (Join-Path ([string]$env:SystemRoot) "System32\OneDriveSetup.exe"))) {
                    if (Test-Path -ErrorAction SilentlyContinue -LiteralPath $setupExe) {
                        $t.OneDriveFile = $setupExe
                        $t.OneDriveArgs = "/uninstall"
                        break
                    }
                }
            }
        }
        $odMachine = Join-Path ([string]$env:ProgramFiles) "Microsoft OneDrive\OneDrive.exe"
        if ((-not [string]::IsNullOrWhiteSpace($t.OneDriveFile)) -and (Test-Path -ErrorAction SilentlyContinue -LiteralPath $odMachine) -and ($t.OneDriveArgs -notmatch '(?i)/allusers')) {
            $t.OneDriveArgs = ($t.OneDriveArgs + " /allusers").Trim()
        }
    } catch {
    } finally {
        $ErrorActionPreference = $oldEap
    }
    return $t
}

function New-UninstallPlan {
    param(
        [AllowEmptyCollection()][array]$Entries = @(),
        [AllowEmptyCollection()][int[]]$Categories = @(),
        [AllowEmptyCollection()][int[]]$ComponentChoices = @(),
        $Components = $null,
        [string]$WindowsOldPath = "",
        [bool]$WindowsOldExists = $false
    )
    $plan = New-Object System.Collections.ArrayList
    $seen = @{}
    $ccDesktop = New-Object System.Collections.ArrayList
    foreach ($cid in @(1, 2, 3, 4, 6, 7, 8)) {
        if ($Categories -notcontains $cid) { continue }
        foreach ($e in @(Get-UninstallCandidates -Entries $Entries -CategoryId $cid)) {
            $key = ($e.Name + "|" + $e.Version).ToLowerInvariant()
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true
            $item = New-UninstallPlanItem -CategoryId $cid -Kind "App" -Name $e.Name -Version $e.Version -Command (New-UninstallCommand $e) -Entry $e
            if ($e.Name -match '(?i)^Adobe Creative Cloud$') { [void]$ccDesktop.Add($item) } else { [void]$plan.Add($item) }
        }
    }
    foreach ($ci in $ccDesktop) { [void]$plan.Add($ci) }

    if ($Categories -contains 9 -and $null -ne $Components) {
        if ($ComponentChoices -contains 2 -and @($Components.CopilotPackages).Count -gt 0) {
            [void]$plan.Add((New-UninstallPlanItem -CategoryId 9 -Kind "Copilot" -Name "Microsoft Copilot" -Extra @($Components.CopilotPackages)))
        }
        if ($ComponentChoices -contains 3 -and -not [string]::IsNullOrWhiteSpace($Components.OneDriveFile)) {
            $odCmd = [pscustomobject]@{ FilePath = $Components.OneDriveFile; Arguments = $Components.OneDriveArgs; Method = "OneDriveSetup"; Silent = $true; OfficeProductId = "" }
            [void]$plan.Add((New-UninstallPlanItem -CategoryId 9 -Kind "OneDrive" -Name "Microsoft OneDrive" -Command $odCmd))
        }
        if ($ComponentChoices -contains 1 -and -not [string]::IsNullOrWhiteSpace($Components.EdgeFile)) {
            $edCmd = [pscustomobject]@{ FilePath = $Components.EdgeFile; Arguments = $Components.EdgeArgs; Method = "EdgeSetup"; Silent = $true; OfficeProductId = "" }
            [void]$plan.Add((New-UninstallPlanItem -CategoryId 9 -Kind "Edge" -Name "Microsoft Edge" -Command $edCmd))
        }
    }
    if ($Categories -contains 5 -and $WindowsOldExists -and -not [string]::IsNullOrWhiteSpace($WindowsOldPath)) {
        [void]$plan.Add((New-UninstallPlanItem -CategoryId 5 -Kind "WindowsOld" -Name "Windows.old" -Extra $WindowsOldPath))
    }
    return @($plan)
}

function Get-UninstallOfficialToolHint {
    param([string]$Name)
    $map = @(
        @('(?i)McAfee',      'McAfee Consumer Product Removal (MCPR): https://www.mcafee.com/support/?articleId=TS101331'),
        @('(?i)Norton',      'Norton Remove and Reinstall: https://support.norton.com/sp/en/us/home/current/solutions/kb20080710133834EN'),
        @('(?i)Kaspersky',   'Kaspersky kavremover: https://support.kaspersky.com/common/uninstall/1464'),
        @('(?i)Avast',       'Avast Uninstall Utility: https://www.avast.com/uninstall-utility'),
        @('(?i)\bESET\b',    'ESET Uninstaller: https://support.eset.com/en/kb2289'),
        @('(?i)Adobe',       'Adobe Creative Cloud Cleaner Tool: https://helpx.adobe.com/creative-cloud/kb/cc-cleaner-tool-installation-problems.html'),
        @('(?i)(Microsoft (Office|365|Visio|Project))', 'Microsoft Office Uninstall Support Tool: https://aka.ms/SaRA-OfficeUninstallFromPC'),
        @('(?i)(Autodesk|AutoCAD)', 'Autodesk Clean Uninstall: https://www.autodesk.com/support/technical/article/caas/sfdcarticles/sfdcarticles/Clean-uninstall.html'),
        @('(?i)Armoury Crate', 'Armoury Crate Uninstall Tool: https://www.asus.com/support/ (tim "Armoury Crate Uninstall Tool")')
    )
    foreach ($m in $map) {
        if ($Name -match $m[0]) { return $m[1] }
    }
    return ""
}

function Invoke-UninstallProcess {
    param([string]$FilePath, [string]$Arguments = "")
    $Script:UninstallExecCount++
    try {
        $sp = @{ FilePath = $FilePath; Wait = $true; PassThru = $true; ErrorAction = "Stop" }
        if (-not [string]::IsNullOrWhiteSpace($Arguments)) { $sp["ArgumentList"] = $Arguments }
        $p = Start-Process @sp
        if ($null -eq $p) { return 0 }
        return [int](To-Int64 $p.ExitCode -1)
    } catch {
        Write-Host (U "      [!] Kh\u00F4ng ch\u1EA1y \u0111\u01B0\u1EE3c tr\u00ECnh g\u1EE1: $($_.Exception.Message)") -ForegroundColor Yellow
        return -1
    }
}

function Invoke-WindowsOldRemoval {
    param([string]$Path)
    if (-not (Test-SafeWindowsOldPath -Path $Path -SystemDrive $env:SystemDrive -SystemRoot $env:SystemRoot)) {
        Write-Host (U "      [!] \u0110\u01B0\u1EDDng d\u1EABn kh\u00F4ng h\u1EE3p l\u1EC7, t\u1EEB ch\u1ED1i xo\u00E1: $Path") -ForegroundColor Red
        return -2
    }
    try {
        $it = Get-Item -LiteralPath $Path -Force -ErrorAction Stop
        if (($it.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
            Write-Host (U "      [!] Windows.old l\u00E0 li\u00EAn k\u1EBFt (reparse point), t\u1EEB ch\u1ED1i xo\u00E1.") -ForegroundColor Red
            return -2
        }
    } catch {
        return -2
    }
    $q = '"' + $Path + '"'
    [void](Invoke-UninstallProcess -FilePath "cmd.exe" -Arguments ("/c takeown /F " + $q + " /R /SKIPSL /A /D Y >nul 2>&1"))
    [void](Invoke-UninstallProcess -FilePath "cmd.exe" -Arguments ("/c icacls " + $q + " /grant *S-1-5-32-544:F /T /L /C /Q >nul 2>&1"))
    [void](Invoke-UninstallProcess -FilePath "cmd.exe" -Arguments ("/c rd /s /q " + $q))
    if (Test-Path -ErrorAction SilentlyContinue -LiteralPath $Path) { return 1 }
    return 0
}

function Invoke-CopilotRemoval {
    param([AllowEmptyCollection()][string[]]$Packages = @())
    $Script:UninstallExecCount++
    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    $failed = 0
    try {
        foreach ($full in $Packages) {
            try {
                Remove-AppxPackage -Package $full -AllUsers -ErrorAction Stop -WarningAction SilentlyContinue
            } catch {
                try { Remove-AppxPackage -Package $full -ErrorAction Stop -WarningAction SilentlyContinue } catch { $failed++ }
            }
        }
        if (Get-Command Get-AppxProvisionedPackage -ErrorAction SilentlyContinue) {
            @(Get-AppxProvisionedPackage -Online 2>$null | Where-Object { $_.DisplayName -match '(?i)Copilot' }) | ForEach-Object {
                [void](Remove-AppxProvisionedPackage -Online -PackageName $_.PackageName -ErrorAction SilentlyContinue 2>$null)
            }
        }
        foreach ($hive in @([Microsoft.Win32.Registry]::CurrentUser, [Microsoft.Win32.Registry]::LocalMachine)) {
            $k = $null
            try {
                $k = $hive.CreateSubKey('Software\Policies\Microsoft\Windows\WindowsCopilot')
                if ($null -ne $k) { $k.SetValue("TurnOffWindowsCopilot", 1, [Microsoft.Win32.RegistryValueKind]::DWord) }
            } catch {
            } finally {
                if ($null -ne $k) { $k.Close() }
            }
        }
    } finally {
        $ErrorActionPreference = $oldEap
    }
    return $failed
}

function New-UninstallSystemRestorePoint {
    $oldEap = $ErrorActionPreference
    $ErrorActionPreference = "SilentlyContinue"
    try {
        $r = Invoke-CimMethod -Namespace "root\default" -ClassName "SystemRestore" -MethodName "CreateRestorePoint" -Arguments @{
            Description = "RinPC - Truoc khi go cai dat phan mem"; RestorePointType = [uint32]12; EventType = [uint32]100
        } -ErrorAction Stop
        return [int](To-Int64 $r.ReturnValue -1)
    } catch {
        return -1
    } finally {
        $ErrorActionPreference = $oldEap
    }
}

function Invoke-UninstallPlan {
    param([AllowEmptyCollection()][array]$Plan = @(), [switch]$DryRun)
    $results = New-Object System.Collections.ArrayList
    $total = @($Plan).Count
    $i = 0
    foreach ($item in $Plan) {
        $i++
        $label = $item.Name
        if (-not [string]::IsNullOrWhiteSpace($item.Version)) { $label = $label + " " + $item.Version }
        Write-Host (U "  [$i/$total] \u0110ang g\u1EE1: $label") -ForegroundColor Cyan
        $code = 0
        if ($DryRun) {
            [void]$results.Add([pscustomobject]@{ Item = $item; ExitCode = 0; DryRun = $true })
            continue
        }
        switch ($item.Kind) {
            "WindowsOld" { $code = Invoke-WindowsOldRemoval -Path ([string]$item.Extra) }
            "Copilot"    { $code = Invoke-CopilotRemoval -Packages @($item.Extra) }
            "OneDrive" {
                Get-Process -Name "OneDrive" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
                $code = Invoke-UninstallProcess -FilePath $item.Command.FilePath -Arguments $item.Command.Arguments
            }
            default {
                $argLine = [string]$item.Command.Arguments
                if ($item.Command.Method -eq "OfficeMsiSetup") {
                    $cfg = Join-Path ([System.IO.Path]::GetTempPath()) ("RinPC_OfficeUninstall_" + $item.Command.OfficeProductId + ".xml")
                    $xml = '<Configuration Product="' + $item.Command.OfficeProductId + '"><Display Level="none" CompletionNotice="no" SuppressModal="yes" AcceptEula="yes" /><Setting Id="SETUP_REBOOT" Value="Never" /></Configuration>'
                    [System.IO.File]::WriteAllText($cfg, $xml)
                    $argLine = $argLine.Replace("{CONFIG}", $cfg)
                }
                if ($item.Command.Method -eq "None") {
                    $code = -1
                } else {
                    if (-not $item.Command.Silent) {
                        Write-Host (U "      [i] Tr\u00ECnh g\u1EE1 n\u00E0y kh\u00F4ng h\u1ED7 tr\u1EE3 ch\u1EA1y \u1EA9n: h\u00E3y b\u1EA5m Next/Uninstall tr\u00EAn c\u1EEDa s\u1ED5 v\u1EEBa m\u1EDF.") -ForegroundColor Yellow
                    }
                    $code = Invoke-UninstallProcess -FilePath $item.Command.FilePath -Arguments $argLine
                }
                if ($item.Command.Method -eq "OfficeMsiSetup") {
                    Remove-Item -LiteralPath $cfg -Force -ErrorAction SilentlyContinue
                }
            }
        }
        [void]$results.Add([pscustomobject]@{ Item = $item; ExitCode = $code; DryRun = $false })
    }
    return @($results)
}

function Test-UninstallItemStillPresent {
    param($Item, [AllowEmptyCollection()][array]$AfterEntries = @(), $AfterComponents = $null)
    switch ($Item.Kind) {
        "App" {
            $hit = @($AfterEntries | Where-Object { (Test-UninstallEntryUsable $_) -and ($_.RegistryPath -eq $Item.Entry.RegistryPath -or ($_.Name -eq $Item.Entry.Name -and $_.Version -eq $Item.Entry.Version)) })
            return ($hit.Count -gt 0)
        }
        "WindowsOld" { return (Test-Path -ErrorAction SilentlyContinue -LiteralPath ([string]$Item.Extra)) }
        "Copilot"    { return (@($AfterComponents.CopilotPackages).Count -gt 0) }
        "OneDrive"   { return (-not [string]::IsNullOrWhiteSpace($AfterComponents.OneDriveFile)) }
        "Edge"       { return (-not [string]::IsNullOrWhiteSpace($AfterComponents.EdgeFile)) }
    }
    return $false
}

function Get-UninstallLeftoverCandidates {
    param(
        [AllowEmptyCollection()][array]$Items = @(),
        [AllowEmptyCollection()][array]$RemainingEntries = @(),
        [switch]$AppData
    )
    $targets = New-Object System.Collections.ArrayList
    $protected = Get-UninstallProtectedPaths
    $apps = @($Items | Where-Object { $_.Kind -eq "App" })
    if (-not $AppData) {
        $pfRoots = @(@($env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramData) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        $remainingLocs = @($RemainingEntries | ForEach-Object { [string]$_.InstallLocation } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        foreach ($it in $apps) {
            $loc = [Environment]::ExpandEnvironmentVariables([string]$it.Entry.InstallLocation).Trim().Trim('"')
            if ([string]::IsNullOrWhiteSpace($loc)) { continue }
            if (-not (Test-SafeLeftoverPath -Path $loc -AllowedRoots $pfRoots -ProtectedPaths $protected)) { continue }
            $shared = $false
            foreach ($rl in $remainingLocs) {
                if ((Test-PathIsUnderOrEqual $rl $loc) -or (Test-PathIsUnderOrEqual $loc $rl)) { $shared = $true; break }
            }
            if (-not $shared) { [void]$targets.Add((ConvertTo-NormalizedWinPath $loc)) }
        }
        return @($targets | Select-Object -Unique)
    }
    $appRoots = @(@($env:APPDATA, $env:LOCALAPPDATA) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $rules = @(
        @{ Vendor = "Autodesk";       Rx = '(?i)^AutoCAD';   AppRx = '(?i)\bAutoCAD\b' },
        @{ Vendor = "Adobe";          Rx = '(?i)Photoshop';  AppRx = '(?i)Photoshop' },
        @{ Vendor = "Foxit Software"; Rx = '.*';             AppRx = '(?i)Foxit' },
        @{ Vendor = "ABBYY";          Rx = '(?i)FineReader'; AppRx = '(?i)ABBYY' },
        @{ Vendor = "Adobe";          Rx = '(?i)^Acrobat';   AppRx = '(?i)(Acrobat|Adobe Reader)' },
        @{ Vendor = "Adobe";          Rx = '(?i)(Creative Cloud|Illustrator|Premiere|After Effects|InDesign|Lightroom|Media Encoder|Audition|Animate|Dreamweaver|Bridge|\bXD\b|OOBE|CoreSync|AAMUpdater)'
           AppRx = '(?i)^Adobe (Creative Cloud|Photoshop|Illustrator|Premiere|After Effects|InDesign|InCopy|Lightroom|Media Encoder|Audition|Animate|Dreamweaver|XD|Bridge|Character Animator|Dimension|Substance|Fresco|Prelude)' }
    )
    foreach ($rule in $rules) {
        # Only when this product was removed AND no entry of the same product family remains installed
        $wasRemoved = (@($apps | Where-Object { $_.Name -match $rule.AppRx }).Count -gt 0)
        $stillThere = (@($RemainingEntries | Where-Object { (Test-UninstallEntryUsable $_) -and ([string]$_.Name -match $rule.AppRx) }).Count -gt 0)
        if ((-not $wasRemoved) -or $stillThere) { continue }
        foreach ($ar in $appRoots) {
            $vdir = Join-Path $ar $rule.Vendor
            if (-not (Test-Path -ErrorAction SilentlyContinue -LiteralPath $vdir)) { continue }
            foreach ($d in @(Get-ChildItem -LiteralPath $vdir -Directory -Force -ErrorAction SilentlyContinue)) {
                if ($d.Name -match $rule.Rx -and (Test-SafeLeftoverPath -Path $d.FullName -AllowedRoots $appRoots -ProtectedPaths $protected)) {
                    [void]$targets.Add((ConvertTo-NormalizedWinPath $d.FullName))
                }
            }
        }
    }
    return @($targets | Select-Object -Unique)
}

function Test-UninstallFolderDeletable {
    param([string]$Path, [AllowEmptyCollection()][string[]]$Roots = @(), [switch]$AllowBinaries)
    if (-not (Test-Path -ErrorAction SilentlyContinue -LiteralPath $Path)) { return $false }
    # Refuse if the folder or any ancestor up to its allowed root is a junction / symlink
    $cur = $Path
    for ($guard = 0; $guard -lt 32; $guard++) {
        try {
            $gi = Get-Item -LiteralPath $cur -Force -ErrorAction Stop
            if (($gi.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) { return $false }
        } catch { return $false }
        $atRoot = $false
        foreach ($r in $Roots) { if ((ConvertTo-NormalizedWinPath $cur).ToLowerInvariant() -eq (ConvertTo-NormalizedWinPath $r).ToLowerInvariant()) { $atRoot = $true } }
        if ($atRoot) { break }
        $parent = Split-Path -Path $cur -Parent
        if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $cur) { break }
        $cur = $parent
    }
    if ($AllowBinaries) { return $true }
    # Refuse if executable binaries still remain (shared / still-used program folder)
    $bin = @(Get-ChildItem -LiteralPath $Path -Recurse -Force -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -match '^\.(exe|dll|sys)$' } | Select-Object -First 1)
    return ($bin.Count -eq 0)
}

function Remove-UninstallLeftovers {
    param([AllowEmptyCollection()][string[]]$Paths = @(), [AllowEmptyCollection()][string[]]$ApprovedPaths = @(), [switch]$AllowBinaries)
    $removed = New-Object System.Collections.ArrayList
    $roots = @(@($env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramData, $env:APPDATA, $env:LOCALAPPDATA) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $approvedLower = @($ApprovedPaths | ForEach-Object { (ConvertTo-NormalizedWinPath $_).ToLowerInvariant() })
    foreach ($t in @($Paths | Select-Object -Unique)) {
        if ($approvedLower -notcontains (ConvertTo-NormalizedWinPath $t).ToLowerInvariant()) { continue }
        $ok = Test-UninstallFolderDeletable -Path $t -Roots $roots -AllowBinaries:$AllowBinaries
        if (-not $ok) { continue }
        # rd /s /q removes junctions without following them (Remove-Item -Recurse in PS 5.1 may follow)
        & cmd.exe /d /c ('rd /s /q "' + $t + '"') 2>$null | Out-Null
        if (-not (Test-Path -ErrorAction SilentlyContinue -LiteralPath $t)) { [void]$removed.Add($t) }
    }
    return @($removed)
}

function Show-UninstallWarningBox {
    param([bool]$HasDangerous)
    $w = Get-ConsoleWidth
    $line = (U "\u2550") * $w
    Write-Host ""
    Write-Host $line -ForegroundColor Red
    Write-Host (U "  [!] C\u1EA2NH B\u00C1O: C\u00C1C PH\u1EA6N M\u1EC0M / TH\u01AF M\u1EE4C TR\u00CAN S\u1EBC B\u1ECA G\u1EE0 B\u1ECE V\u00C0 XO\u00C1 S\u1EA0CH, KH\u00D4NG TH\u1EC2 HO\u00C0N T\u00C1C!") -ForegroundColor Red
    Write-Host (U "  [!] H\u00E3y KI\u1EC2M TRA & SAO L\u01AFU d\u1EEF li\u1EC7u quan tr\u1ECDng (b\u1EA3n v\u1EBD, t\u00E0i li\u1EC7u, gi\u1EA5y ph\u00E9p/serial, c\u1EA5u h\u00ECnh) tr\u01B0\u1EDBc khi xo\u00E1.") -ForegroundColor Yellow
    Write-Host (U "  [!] \u0110\u00F3ng to\u00E0n b\u1ED9 ph\u1EA7n m\u1EC1m \u0111ang m\u1EDF. M\u00E1y c\u00F3 th\u1EC3 c\u1EA7n kh\u1EDFi \u0111\u1ED9ng l\u1EA1i sau khi g\u1EE1.") -ForegroundColor Yellow
    Write-Host (U "  [i] Driver, Visual C++, .NET, WebView2, Windows Defender v\u00E0 d\u1EEF li\u1EC7u c\u00E1 nh\u00E2n (Desktop, Documents...) KH\u00D4NG b\u1ECB \u0111\u1EE5ng t\u1EDBi.") -ForegroundColor Gray
    if ($HasDangerous) {
        Write-Host (U "  [!] C\u00F3 m\u1EE5c Windows.old / Th\u00E0nh ph\u1EA7n Windows: s\u1EBD ph\u1EA3i x\u00E1c nh\u1EADn l\u1EA7n 2 b\u1EB1ng c\u00E1ch g\u00F5 ch\u1EEF XOA.") -ForegroundColor Red
    }
    Write-Host $line -ForegroundColor Red
}

function Start-UninstallWizard {
    Write-SectionHeader -Title (U "G\u1EE0 C\u00C0I \u0110\u1EB6T S\u1EA0CH PH\u1EA6N M\u1EC0M (QUY\u1EC0N ADMINISTRATOR)") -Subtitle (U "Ch\u1ECDn danh m\u1EE5c -> Xem tr\u01B0\u1EDBc -> C\u1EA3nh b\u00E1o -> X\u00E1c nh\u1EADn Y/N -> G\u1EE1 t\u1EF1 \u0111\u1ED9ng -> B\u00E1o c\u00E1o + Nh\u1EADt k\u00FD tr\u00EAn Desktop")
    if (-not $Script:IsWindowsOs) {
        Write-Host (U "  [!] Ch\u1EE9c n\u0103ng g\u1EE1 c\u00E0i \u0111\u1EB7t ch\u1EC9 ch\u1EA1y tr\u00EAn Windows.") -ForegroundColor Yellow
        return
    }
    if (-not (Test-IsAdministrator)) {
        Write-Host (U "  [!] C\u1EA7n quy\u1EC1n Administrator \u0111\u1EC3 g\u1EE1 c\u00E0i \u0111\u1EB7t. H\u00E3y ch\u1EA1y l\u1EA1i v\u00E0 \u0111\u1ED3ng \u00FD UAC.") -ForegroundColor Yellow
        return
    }
    $defs = Get-UninstallCategoryDefinitions
    $winOldPath = Join-Path ([string]$env:SystemDrive + "\") "Windows.old"
    while ($true) {
        Write-Host (U "  [*] \u0110ang qu\u00E9t danh s\u00E1ch ph\u1EA7n m\u1EC1m \u0111\u00E3 c\u00E0i...") -ForegroundColor DarkGray
        $entries = Get-UninstallRegistryEntries
        $comps = Get-WindowsComponentTargets -Entries $entries
        $winOldExists = Test-Path -ErrorAction SilentlyContinue -LiteralPath $winOldPath
        Write-Host ""
        Write-Host (U "  CH\u1ECCN DANH M\u1EE4C C\u1EA6N G\u1EE0 S\u1EA0CH (c\u00F3 th\u1EC3 ch\u1ECDn nhi\u1EC1u, v\u00ED d\u1EE5: 1,3,5):") -ForegroundColor Cyan
        foreach ($d in $defs) {
            $found = ""
            switch ($d.Kind) {
                "Apps"       { $found = (U "ph\u00E1t hi\u1EC7n: ") + @(Get-UninstallCandidates -Entries $entries -CategoryId $d.Id).Count }
                "WindowsOld" { if ($winOldExists) { $found = U "C\u00D3" } else { $found = U "kh\u00F4ng c\u00F3" } }
                "WinComponents" {
                    $n = 0
                    if (-not [string]::IsNullOrWhiteSpace($comps.EdgeFile)) { $n++ }
                    if (@($comps.CopilotPackages).Count -gt 0) { $n++ }
                    if (-not [string]::IsNullOrWhiteSpace($comps.OneDriveFile)) { $n++ }
                    $found = (U "ph\u00E1t hi\u1EC7n: ") + $n + "/3"
                }
            }
            $color = "White"
            if ($d.Id -in @(5, 9)) { $color = "Red" }
            Write-Host ("   [{0}] {1}  ({2})" -f $d.Id, $d.Title, $found) -ForegroundColor $color
        }
        Write-Host (U "   [0] Quay l\u1EA1i Menu ch\u00EDnh") -ForegroundColor Gray
        $pick = Read-Host (U "  Nh\u1EADp danh m\u1EE5c")
        if ([string]::IsNullOrWhiteSpace($pick) -or $pick.Trim() -eq "0") { return }
        $cats = @(ConvertTo-SelectionList -Text $pick -Max 9)
        if ($cats.Count -eq 0) {
            Write-Host (U "  [!] L\u1EF1a ch\u1ECDn kh\u00F4ng h\u1EE3p l\u1EC7.") -ForegroundColor Yellow
            continue
        }
        $compChoices = @()
        if ($cats -contains 9) {
            Write-Host (U "   Th\u00E0nh ph\u1EA7n Windows: [1] Microsoft Edge   [2] Copilot   [3] OneDrive") -ForegroundColor Cyan
            Write-Host (U "   L\u01B0u \u00FD: Edge c\u00F3 th\u1EC3 b\u1ECB Microsoft ch\u1EB7n g\u1EE1 (ngo\u00E0i EEA) v\u00E0 Windows Update c\u00F3 th\u1EC3 c\u00E0i l\u1EA1i; WebView2 lu\u00F4n \u0111\u01B0\u1EE3c gi\u1EEF. OneDrive: t\u1EC7p ch\u1EC9 l\u01B0u tr\u00EAn m\u00E2y s\u1EBD kh\u00F4ng c\u00F2n truy c\u1EADp offline, th\u01B0 m\u1EE5c OneDrive c\u1EE7a b\u1EA1n KH\u00D4NG b\u1ECB xo\u00E1.") -ForegroundColor DarkYellow
            $cp = Read-Host (U "  Ch\u1ECDn th\u00E0nh ph\u1EA7n (v\u00ED d\u1EE5 2,3 - Enter = t\u1EA5t c\u1EA3)")
            if ([string]::IsNullOrWhiteSpace($cp)) { $compChoices = @(1, 2, 3) } else { $compChoices = @(ConvertTo-SelectionList -Text $cp -Max 3) }
        }

        $plan = @(New-UninstallPlan -Entries $entries -Categories $cats -ComponentChoices $compChoices -Components $comps -WindowsOldPath $winOldPath -WindowsOldExists $winOldExists)
        if ($plan.Count -eq 0) {
            Write-Host (U "  [i] Kh\u00F4ng ph\u00E1t hi\u1EC7n ph\u1EA7n m\u1EC1m / th\u01B0 m\u1EE5c n\u00E0o thu\u1ED9c danh m\u1EE5c \u0111\u00E3 ch\u1ECDn.") -ForegroundColor Green
            continue
        }

        $rows = New-Object System.Collections.ArrayList
        $idx = 0
        foreach ($p in $plan) {
            $idx++
            $mode = U "C\u00F3 giao di\u1EC7n (b\u1EA5m tay)"
            if ($p.Kind -eq "WindowsOld") { $mode = (U "Xo\u00E1 th\u01B0 m\u1EE5c: ") + [string]$p.Extra }
            elseif ($p.Kind -eq "Copilot") { $mode = "Remove-AppxPackage (" + @($p.Extra).Count + " package)" }
            elseif ($null -ne $p.Command -and $p.Command.Silent) { $mode = (U "T\u1EF1 \u0111\u1ED9ng \u1EA9n - ") + $p.Command.Method }
            $tone = "Warn"
            if ($p.CategoryId -in @(5, 9)) { $tone = "Bad" }
            [void]$rows.Add((New-KvRow ((U "#{0}  [M\u1EE5c {1}]") -f $idx, $p.CategoryId) ("{0} {1}  |  {2}" -f $p.Name, $p.Version, $mode) $tone))
        }
        Write-SectionHeader -Title (U "XEM TR\u01AF\u1EDAC DANH S\u00C1CH S\u1EBC G\u1EE0 ($($plan.Count) m\u1EE5c)")
        Write-KeyValueTable -Rows @($rows) -KeyWidth 18
        $planNames = @($plan | ForEach-Object { $_.Name })
        $remainPre = @($entries | Where-Object { $planNames -notcontains $_.Name })
        $prevDirs = @(Get-UninstallLeftoverCandidates -Items $plan -RemainingEntries $remainPre)
        $prevAppData = @(Get-UninstallLeftoverCandidates -Items $plan -RemainingEntries $remainPre -AppData)
        if ($prevDirs.Count -gt 0) {
            Write-Host (U "  Th\u01B0 m\u1EE5c c\u00E0i \u0111\u1EB7t s\u1EBD \u0111\u01B0\u1EE3c d\u1ECDn n\u1EBFu c\u00F2n s\u00F3t sau khi g\u1EE1 (ch\u1EC9 khi b\u00EAn trong kh\u00F4ng c\u00F2n file .exe/.dll):") -ForegroundColor Yellow
            foreach ($pd in $prevDirs) { Write-Host ("    - " + $pd) -ForegroundColor DarkYellow }
        }

        $needSecond = (@($plan | Where-Object { $_.CategoryId -in @(5, 9) }).Count -gt 0)
        Show-UninstallWarningBox -HasDangerous $needSecond
        $a1 = Read-Host (U "  B\u1EA1n \u0111\u00E3 ki\u1EC3m tra d\u1EEF li\u1EC7u v\u00E0 \u0110\u1ED2NG \u00DD g\u1EE1 s\u1EA1ch? (Y = \u0110\u1ED3ng \u00FD / N = Hu\u1EF7)")
        $a2 = ""
        if ($needSecond -and $a1 -match '^(?i)(Y|YES|CO)$') {
            $a2 = Read-Host (U "  X\u00C1C NH\u1EACN L\u1EA6N 2: g\u00F5 ch\u1EEF XOA \u0111\u1EC3 ti\u1EBFp t\u1EE5c (g\u00F5 kh\u00E1c = Hu\u1EF7)")
        }
        if (-not (Test-UninstallConfirmation -FirstAnswer $a1 -SecondAnswer $a2 -NeedSecond $needSecond)) {
            Write-Host (U "  [OK] \u0110\u00E3 hu\u1EF7. Kh\u00F4ng c\u00F3 thay \u0111\u1ED5i n\u00E0o tr\u00EAn m\u00E1y.") -ForegroundColor Green
            continue
        }
        $withAppData = $false
        if ($prevAppData.Count -gt 0) {
            Write-Host (U "  Th\u01B0 m\u1EE5c c\u1EA5u h\u00ECnh ng\u01B0\u1EDDi d\u00F9ng (AppData) c\u00F3 th\u1EC3 xo\u00E1 th\u00EAm:") -ForegroundColor Yellow
            foreach ($pa in $prevAppData) { Write-Host ("    - " + $pa) -ForegroundColor DarkYellow }
            $ad = Read-Host (U "  Xo\u00E1 lu\u00F4n c\u1EA5u h\u00ECnh ng\u01B0\u1EDDi d\u00F9ng (AppData) c\u1EE7a c\u00E1c ph\u1EA7n m\u1EC1m n\u00E0y? (Y = Xo\u00E1 / Enter = Gi\u1EEF l\u1EA1i)")
            $withAppData = ($ad -match '^(?i)Y')
        }

        Write-Host (U "  [*] \u0110ang t\u1EA1o \u0111i\u1EC3m kh\u00F4i ph\u1EE5c h\u1EC7 th\u1ED1ng (System Restore Point)...") -ForegroundColor Cyan
        $rp = New-UninstallSystemRestorePoint
        if ($rp -eq 0) {
            Write-Host (U "  [OK] \u0110\u00E3 g\u1EEDi y\u00EAu c\u1EA7u t\u1EA1o \u0111i\u1EC3m kh\u00F4i ph\u1EE5c (Windows ch\u1EC9 cho t\u1EA1o 1 \u0111i\u1EC3m / 24 gi\u1EDD).") -ForegroundColor Green
        } else {
            Write-Host (U "  [!] Kh\u00F4ng t\u1EA1o \u0111\u01B0\u1EE3c \u0111i\u1EC3m kh\u00F4i ph\u1EE5c (System Protection \u0111ang t\u1EAFt?). V\u1EABn ti\u1EBFp t\u1EE5c theo x\u00E1c nh\u1EADn c\u1EE7a b\u1EA1n.") -ForegroundColor Yellow
        }

        $results = @(Invoke-UninstallPlan -Plan $plan)
        $afterEntries = Get-UninstallRegistryEntries
        $afterComps = Get-WindowsComponentTargets -Entries $afterEntries
        # Some uninstallers (NSIS, OneDriveSetup) finish in a background child process: wait up to 15 s
        for ($wait = 0; $wait -lt 15; $wait++) {
            $pending = @($results | Where-Object { ($_.ExitCode -eq 0) -and (Test-UninstallItemStillPresent -Item $_.Item -AfterEntries $afterEntries -AfterComponents $afterComps) })
            if ($pending.Count -eq 0) { break }
            if ($wait -eq 0) { Write-Host (U "  [*] \u0110ang ch\u1EDD tr\u00ECnh g\u1EE1 ch\u1EA1y n\u1EC1n ho\u00E0n t\u1EA5t...") -ForegroundColor DarkGray }
            Start-Sleep -Seconds 1
            $afterEntries = Get-UninstallRegistryEntries
            $afterComps = Get-WindowsComponentTargets -Entries $afterEntries
        }

        $report = New-Object System.Collections.ArrayList
        $logLines = New-Object System.Collections.ArrayList
        [void]$logLines.Add((U "NH\u1EACT K\u00DD G\u1EE0 C\u00C0I \u0110\u1EB6T S\u1EA0CH PH\u1EA6N M\u1EC0M - ") + (Get-Date).ToString("dd/MM/yyyy HH:mm:ss") + " - " + [Environment]::MachineName)
        [void]$logLines.Add($Script:CopyrightText)
        [void]$logLines.Add("")
        $removedItems = New-Object System.Collections.ArrayList
        $needReboot = $false
        foreach ($r in $results) {
            $it = $r.Item
            $still = Test-UninstallItemStillPresent -Item $it -AfterEntries $afterEntries -AfterComponents $afterComps
            $code = $r.ExitCode
            $status = ""
            $tone = "Good"
            if ($code -in @(3010, 1641)) { $needReboot = $true }
            if (-not $still) {
                $status = U "\u0110\u00C3 G\u1EE0 S\u1EA0CH"
                if ($code -in @(3010, 1641)) { $status = U "\u0110\u00C3 G\u1EE0 - C\u1EA6N KH\u1EDEI \u0110\u1ED8NG L\u1EA0I" }
                [void]$removedItems.Add($it)
            } elseif ($code -in @(3010, 1641)) {
                $status = U "Ch\u1EDD kh\u1EDFi \u0111\u1ED9ng l\u1EA1i \u0111\u1EC3 ho\u00E0n t\u1EA5t (m\u00E3 $code)"; $tone = "Warn"
            } else {
                $status = U "CH\u01AFA G\u1EE0 \u0110\u01AF\u1EE2C (m\u00E3 $code)"; $tone = "Bad"
                if ($it.Kind -eq "Edge") { $status = $status + (U " - Microsoft c\u00F3 th\u1EC3 \u0111ang ch\u1EB7n g\u1EE1 Edge t\u1EA1i khu v\u1EF1c n\u00E0y") }
                $hint = Get-UninstallOfficialToolHint -Name $it.Name
                if (-not [string]::IsNullOrWhiteSpace($hint)) { $status = $status + (U " | C\u00F4ng c\u1EE5 ch\u00EDnh h\u00E3ng: ") + $hint }
            }
            [void]$report.Add((New-KvRow ("{0} {1}" -f $it.Name, $it.Version) $status $tone))
            [void]$logLines.Add(("[{0}] {1} {2} => {3}" -f $it.Kind, $it.Name, $it.Version, $status))
        }
        $postDirs = @(Get-UninstallLeftoverCandidates -Items @($removedItems) -RemainingEntries $afterEntries)
        $left = @(Remove-UninstallLeftovers -Paths $postDirs -ApprovedPaths $prevDirs)
        if ($withAppData) {
            $postAd = @(Get-UninstallLeftoverCandidates -Items @($removedItems) -RemainingEntries $afterEntries -AppData)
            $left += @(Remove-UninstallLeftovers -Paths $postAd -ApprovedPaths $prevAppData -AllowBinaries)
        }
        foreach ($lp in $left) { [void]$logLines.Add((U "[D\u1ECDn th\u01B0 m\u1EE5c s\u00F3t] ") + $lp) }

        Write-SectionHeader -Title (U "K\u1EBET QU\u1EA2 G\u1EE0 C\u00C0I \u0110\u1EB6T")
        Write-KeyValueTable -Rows @($report) -KeyWidth 40
        Write-Host (U "  [i] \u0110\u00E3 d\u1ECDn $($left.Count) th\u01B0 m\u1EE5c c\u00F2n s\u00F3t l\u1EA1i.") -ForegroundColor Gray
        if ($needReboot) {
            Write-Host (U "  [!] Vui l\u00F2ng KH\u1EDEI \u0110\u1ED8NG L\u1EA0I m\u00E1y \u0111\u1EC3 ho\u00E0n t\u1EA5t vi\u1EC7c g\u1EE1.") -ForegroundColor Yellow
        }
        try {
            $desk = [Environment]::GetFolderPath("Desktop")
            if ([string]::IsNullOrWhiteSpace($desk)) { $desk = [System.IO.Path]::GetTempPath() }
            $logPath = Join-Path $desk ("RinPC_GoCaiDat_" + (Get-Date).ToString("yyyyMMdd_HHmmss") + ".txt")
            [System.IO.File]::WriteAllLines($logPath, [string[]]@($logLines), (New-Object System.Text.UTF8Encoding($true)))
            Write-Host (U "  [OK] Nh\u1EADt k\u00FD \u0111\u00E3 l\u01B0u: $logPath") -ForegroundColor Green
        } catch {
        }
        [void](Read-Host (U "  Nh\u1EA5n Enter \u0111\u1EC3 quay l\u1EA1i danh m\u1EE5c g\u1EE1 c\u00E0i \u0111\u1EB7t"))
    }
}

# ---------------------------------------------------------------------------
# 11. AUTOMATED SELF-TEST SUITE (-SELFTEST FOR CI & CROSS-PLATFORM VERIFY)
# ---------------------------------------------------------------------------
function Invoke-RinPcSelfTest {
    Write-SectionHeader -Title "AUTOMATED SELF-TEST SUITE (--selftest)" `
        -Subtitle "Verifying Unicode, Consolas Glyph Safety, PS 5.1 IDictionary, Hardware Decoders, Security & Word (.docx)"

    $Script:SelfTestPassed = 0
    $Script:SelfTestFailed = 0

    function Assert-Test {
        param([string]$TestName, [bool]$Condition, [string]$FailDetail = "")
        if ($Condition) {
            Write-Host "  [PASS] $TestName" -ForegroundColor Green
            $Script:SelfTestPassed++
        } else {
            Write-Host "  [FAIL] $TestName -- $FailDetail" -ForegroundColor Red
            $Script:SelfTestFailed++
        }
    }

    # Test 1: Exact Copyright & Unicode U() Integrity
    $expectedCopy = ("Copyright " + [char]0x00A9 + " - Ti" + [char]0x1EBF + "n Ph" + [char]0x1EA1 + "m - BQLDA " + [char]0x0110 + "TXD C" + [char]0x00F4 + "ng tr" + [char]0x00EC + "nh N" + [char]0x00F4 + "ng Nghi" + [char]0x1EC7 + "p TP " + [char]0x0110 + [char]0x1ED3 + "ng Nai")
    Assert-Test "1. Copyright & Unicode U() exact match" ($Script:CopyrightText -eq $expectedCopy) "Got: $($Script:CopyrightText)"

    # Test 2: JEDEC RAM Hex & PartNumber Vendor Decoder
    $vHynix   = Resolve-RamVendor -RawVendor "0x80AD" -PartNumber ""
    $vSamsung = Resolve-RamVendor -RawVendor "0000" -PartNumber "M471A2K43EB1-CWE"
    $vKing    = Resolve-RamVendor -RawVendor "" -PartNumber "KF432C16BB/16"
    Assert-Test "2. JEDEC RAM vendor & PartNumber decoder" ($vHynix -eq "SK Hynix" -and $vSamsung -eq "Samsung" -and $vKing -eq "Kingston") "Got: $vHynix | $vSamsung | $vKing"

    # Test 3: 64-bit GPU VRAM Decoder & To-Int64 uint32::MaxValue (4294967295) overflow immunity
    $twelveGB  = [int64]12884901888
    $twoGB     = [int64]2147483648
    $byteArr   = [BitConverter]::GetBytes($twelveGB)
    $parsed64  = Convert-RegistryVramBytes -RawValue $twelveGB
    $parsedBin = Convert-RegistryVramBytes -RawValue $byteArr
    $parsedNeg = Convert-RegistryVramBytes -RawValue ([int]-2147483648)
    $u32Max    = To-Int64 ([uint32]4294967295) -1
    Assert-Test "3. 64-bit GPU VRAM (>4GB 12GB RTX, signed 2GB) & To-Int64 uint32::MaxValue" ($parsed64 -eq $twelveGB -and $parsedBin -eq $twelveGB -and $parsedNeg -eq $twoGB -and $u32Max -eq 4294967295) "Got: $parsed64 / $parsedBin / $parsedNeg / $u32Max"

    # Test 4: Mainboard LGA1700 / B760 & AM5 / B650 & Laptop BGA + PS 5.1 OrderedDictionary->IDictionary binding
    $lga1700 = Resolve-PlatformCompatibility -BoardProduct "PRIME B760M-A D4" -BoardVendor "ASUS" -CpuName "13th Gen Intel Core i5-13400" -CpuSocketRaw "LGA1700" -IsLaptop $false -RamSlots 4 -DetectedRamType "DDR4" -BiosMaxRamGB 128
    $am5     = Resolve-PlatformCompatibility -BoardProduct "MAG B650 TOMAHAWK WIFI" -BoardVendor "MSI" -CpuName "AMD Ryzen 7 7800X3D" -CpuSocketRaw "AM5" -IsLaptop $false -RamSlots 4 -DetectedRamType "DDR5" -BiosMaxRamGB 192
    $bgaLap  = Resolve-PlatformCompatibility -BoardProduct "82R9" -BoardVendor "LENOVO" -CpuName "12th Gen Intel Core i5-1235U" -CpuSocketRaw "U3E1" -IsLaptop $true -RamSlots 2 -DetectedRamType "DDR4" -BiosMaxRamGB 32
    $ordSys  = Collect-SystemAndOsInfo
    $ordCpu  = Collect-CpuInfo
    $rbBind  = Collect-RamAndBoardInfo -SystemInfo $ordSys -CpuInfo $ordCpu
    Assert-Test "4. Mainboard compatibility DB & PS 5.1 OrderedDictionary->IDictionary live binding" (
        ($lga1700.StandardSocket -match 'LGA1700') -and
        ($lga1700.SupportedCpus -match '12.*13.*14') -and
        ($am5.StandardSocket -match 'AM5') -and
        ($am5.RamTypeSupported -eq 'DDR5') -and
        ($bgaLap.IsBgaPlatform -eq $true) -and
        ($null -ne $rbBind.Board)
    ) "Platform or IDictionary binding mismatch"

    # Test 5: CPU Max Turbo Boost Lookup (exceeding base clock)
    $turbo12400 = Resolve-CpuMaxTurboGHz -CpuName "12th Gen Intel(R) Core(TM) i5-12400" -MaxClockMHz 2500
    Assert-Test "5. CPU Maximum Turbo frequency lookup (i5-12400 -> 4.4 GHz)" ($turbo12400 -eq 4.4) "Got: $turbo12400"

    # Test 6: USB/PCI VID Peripheral Vendor & EDID Monitor Brand Decoder
    $logi = Resolve-UsbOrPciVendor -DeviceId "HID\VID_046D&PID_C092" -RawManufacturer "(Standard system devices)" -DeviceName "HID-compliant mouse"
    $jbl  = Resolve-UsbOrPciVendor -DeviceId "USB\VID_0ECB&PID_2049" -RawManufacturer "Generic USB Audio" -DeviceName "USB Audio"
    $dellMon = Resolve-EdidManufacturer -Code "DEL"
    Assert-Test "6. USB VID & EDID Monitor manufacturer decoder" ($logi -eq "Logitech" -and $jbl -match "JBL" -and $dellMon -match "Dell") "Got: $logi | $jbl | $dellMon"

    # Test 7: Live Non-Destructive Malware / HackTool / Double-Extension / $RECYCLE.BIN Sandbox Scan
    $sandbox = Join-Path ([System.IO.Path]::GetTempPath()) ("RinPC_SelfTest_" + [Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $sandbox -Force | Out-Null
    try {
        $recDir = Join-Path $sandbox '$RECYCLE.BIN'
        New-Item -ItemType Directory -Path $recDir -Force | Out-Null
        $f1 = Join-Path $sandbox "KMSAuto_Net_Activator.exe"
        $f2 = Join-Path $sandbox "BangBaoGia_2026.pdf.exe"
        $f3 = Join-Path $sandbox "xmrig_miner_v6.exe"
        $f4 = Join-Path $recDir "payload_hidden.exe"
        $f5 = Join-Path $sandbox "TaiLieuBinhThuong.txt"
        [System.IO.File]::WriteAllText($f1, "dummy-test-sample-1")
        [System.IO.File]::WriteAllText($f2, "dummy-test-sample-2")
        [System.IO.File]::WriteAllText($f3, "dummy-test-sample-3")
        [System.IO.File]::WriteAllText($f4, "dummy-test-sample-4")
        [System.IO.File]::WriteAllText($f5, "clean-text-file")

        $scanRes = Invoke-SecurityAudit -ScanMode "CustomPath" -CustomScanRoots @($sandbox)
        $hitCount = $scanRes.Findings.Count
        $allPreserved = ((Test-Path -LiteralPath $f1) -and (Test-Path -LiteralPath $f2) -and (Test-Path -LiteralPath $f3) -and (Test-Path -LiteralPath $f4) -and (Test-Path -LiteralPath $f5))
        $hasCleanupCmds = ($hitCount -ge 4) -and (-not [string]::IsNullOrWhiteSpace($scanRes.Findings[0].CmdCleanup)) -and (-not [string]::IsNullOrWhiteSpace($scanRes.Findings[0].ExplorerJump))

        Assert-Test "7. Security scanner detects KMS/HackTool/Double-Ext/RecycleBin in sandbox (4/4)" ($hitCount -eq 4) "Detected: $hitCount"
        Assert-Test "8. Security scanner is 100% non-destructive (0 silent deletions)" $allPreserved "Files were unexpectedly deleted!"
        Assert-Test "9. Security findings include Explorer file link & CMD/PS cleanup commands" $hasCleanupCmds "Missing cleanup guidance"

        # Test 8: Console TUI Table Renderer Smoke Test & Word (.docx) OpenXML Generation (using OrderedDictionary mock!)
        $mockBundle = [ordered]@{
            System = [ordered]@{
                ComputerName = "PC-NGHIEMTHU-01"; Manufacturer = "Dell Inc."; Model = "OptiPlex 7010 Tower"
                SystemFamily = "OptiPlex"; SystemSKU = "OPT-7010-VN"; SerialNumber = "9XYZ123"
                UUID = "11223344-5566-7788-99AA-BBCCDDEEFF00"; ChassisType = "Desktop / PC"
                IsLaptop = $false; IsVirtual = $false; MachineNature = (U "M\u00E1y t\u00EDnh v\u1EADt l\u00FD th\u1EADt (Physical Hardware)")
                BiosInfo = "Dell Inc. - Ver: 1.14.0 (15/08/2026)"; BootAndSecurity = "Boot: UEFI | Secure Boot: Enabled | TPM 2.0"
                OsFullName = "Microsoft Windows 11 Pro (64-bit) - Version 24H2 (Build 26100)"; OsInstallDate = "01/12/2026 09:00"
                Uptime = (U "2 ng\u00E0y 4 gi\u1EDD 15 ph\u00FAt"); BatteryInfo = (U "Kh\u00F4ng c\u00F3 Pin (M\u00E1y b\u00E0n / Desktop)")
            }
            Cpu = [ordered]@{
                Name = "13th Gen Intel(R) Core(TM) i5-13400"; Vendor = "Intel Corporation (GenuineIntel)"
                CoresThreads = (U "10 Nh\u00E2n v\u1EADt l\u00FD (Cores) / 16 Lu\u1ED3ng x\u1EED l\u00FD (Threads)"); SocketRaw = "LGA1700"
                BaseClockText = "2.50 GHz (2500 MHz)"; CurrentClockText = "4.10 GHz (4100 MHz)"
                MaxClockText = (U "Turbo Boost t\u1ED1i \u0111a l\u00EAn t\u1EDBi ~4.60 GHz (4,600 MHz) | Xung chu\u1EA9n SMBIOS \u0111\u1ECDc: 2.50 GHz (2500 MHz)")
                CacheText = "L2 Cache: 9.5 MB  |  L3 Cache: 20 MB"; Virtualization = (U "\u0110ang B\u1EACT (Enabled)")
            }
            Board = [ordered]@{
                Manufacturer = "ASUS"; Model = "PRIME B760M-A D4"; Version = "Rev 1.0x"; SerialNumber = "MB-SN-889900"
                Chipset = $lga1700.Chipset; StandardSocket = $lga1700.StandardSocket; SupportedCpus = $lga1700.SupportedCpus
                TotalRamSlots = 4; UsedRamSlots = 2; FreeRamSlots = 2; RamTypeSupported = $lga1700.RamTypeSupported
                MinRamSupported = $lga1700.MinRamSupported; MaxRamSupported = $lga1700.MaxRamSupported
                CompatibleRamVendors = $lga1700.CompatibleRamVendors
            }
            Ram = [ordered]@{
                InstalledBytes = [int64]17179869184; InstalledText = "16.00 GB"
                UsableBytes = [int64]16911433728; UsableText = (U "15.75 GB kh\u1EA3 d\u1EE5ng tr\u00EAn Windows (Ph\u1EA7n c\u1EE9ng / iGPU gi\u1EEF l\u1EA1i: 256 MB)")
                CurrentUsageText = (U "\u0110ang d\u00F9ng: 6.20 GB (39.4%) | C\u00F2n tr\u1ED1ng: 9.55 GB")
                SlotsSummary = (U "\u0110\u00E3 c\u1EAFm: 2 / 4 khe v\u1EADt l\u00FD (C\u00F2n tr\u1ED1ng: 2 khe)")
                ChannelMode = "Dual Channel (2 thanh)"; PrimaryRamType = "DDR4"; HasUnderclock = $true
                Sticks = @(
                    [ordered]@{
                        Index = 1; Slot = "DIMM_A2"; Vendor = "Kingston"; PartNumber = "KF432C16BB/8"; SerialNumber = "A1B2C301"
                        CapacityBytes = [int64]8589934592; CapacityText = "8.00 GB"; RamType = "DDR4"; FormFactor = "DIMM (PC Desktop)"
                        Voltage = "1.20 V"; RatedSpeedMTs = 3200; RatedSpeedText = "3200 MT/s (DRAM Clock: 1600 MHz)"
                        ConfiguredSpeedMTs = 2666; ConfiguredSpeedText = "2666 MT/s (DRAM Clock: 1333 MHz)"
                        SpeedStatus = (U "\u0110ang ch\u1EA1y 2666 MT/s th\u1EA5p h\u01A1n th\u00F4ng s\u1ED1 thanh RAM (3200 MT/s)")
                    }
                )
            }
            Storage = [ordered]@{
                PhysicalDisks = @(
                    [ordered]@{
                        Index = 1; Model = "Samsung SSD 980 PRO 500GB"; Vendor = "Samsung"; Type = "SSD NVMe PCIe"
                        SerialNumber = "S5GXNF0R123456"; Firmware = "5B2QGXA7"; SizeBytes = [int64]500107862016
                        CapacityText = (Format-BytesDecimalAndBinary 500107862016)
                        SmartSummary = (U "S\u1EE9c kh\u1ECFe: T\u1ED0T (Healthy) | Nhi\u1EC7t \u0111\u1ED9: 37 \u00B0C | \u0110\u00E3 ch\u1EA1y: 48 gi\u1EDD (~2.0 ng\u00E0y) | \u0110\u1ED9 hao m\u00F2n: 0%")
                        IsHealthy = $true
                    }
                )
                Volumes = @(
                    [ordered]@{ Drive = "C:"; Label = "OS"; Kind = (U "\u1ED4 c\u1ED1 \u0111\u1ECBnh"); FileSystem = "NTFS"; TotalText = "465.10 GB"; UsedText = "85.10 GB"; FreeText = "380.00 GB (81.7%)" }
                )
            }
            Gpu = [ordered]@{
                OnboardSummary   = "Intel(R) UHD Graphics 730 (VRAM UMA: 128 MB + Share RAM: 7.88 GB)"
                SharedRamSummary = (U "T\u1ED1i \u0111a 7.88 GB (Windows t\u1EF1 \u0111\u1ED9ng c\u1EA5p ph\u00E1t \u0111\u1ED9ng t\u1EEB ~50% RAM h\u1EC7 th\u1ED1ng)")
                DiscreteSummary  = (U "NVIDIA GeForce RTX 3060 (VRAM r\u1EDDi: 12.00 GB + Share t\u1ED1i \u0111a: 7.88 GB = T\u1ED5ng: 19.88 GB)")
                Adapters = @(
                    [ordered]@{
                        Index = 1; Name = "NVIDIA GeForce RTX 3060"; Vendor = "NVIDIA"; Role = (U "CARD R\u1EDCI (Discrete dGPU)")
                        IsDiscrete = $true; DedicatedVramBytes = $twelveGB; DedicatedVramText = "12.00 GB"
                        SharedMemoryBytes = [int64]8455716864; SharedMemoryText = "7.88 GB"; TotalGraphicsText = "19.88 GB"
                        ResolutionAndHz = "2560 x 1440 @ 144 Hz"; DriverVersion = "32.0.15.6094"
                    }
                )
                Monitors = @(
                    [ordered]@{ Vendor = "Dell (DEL)"; Model = "DELL U2723QE"; Serial = "CN012345"; Year = 2026 }
                )
            }
            Peripherals = [ordered]@{
                Devices = @(
                    [ordered]@{ Category = (U "B\u00E0n ph\u00EDm (Keyboard)"); Name = "Logitech K120 USB Keyboard"; Vendor = "Logitech"; Connection = "USB / 2.4GHz Receiver"; DeviceId = "HID\VID_046D&PID_C31C" }
                    [ordered]@{ Category = (U "Chu\u1ED9t (Mouse)"); Name = "Logitech G102 LIGHTSYNC Mouse"; Vendor = "Logitech"; Connection = "USB / 2.4GHz Receiver"; DeviceId = "HID\VID_046D&PID_C092" }
                    [ordered]@{ Category = (U "Loa / Tai nghe / Micro (Audio)"); Name = "JBL Quantum 100 Headset"; Vendor = "JBL / Harman"; Connection = "Audio Jack / Endpoint"; DeviceId = "USB\VID_0ECB&PID_2049" }
                )
                NetworkAdapters = @(
                    [ordered]@{ Name = "Intel(R) Ethernet Connection I219-V"; Vendor = "Intel"; MAC = "00:1A:2B:3C:4D:5E"; IPv4 = "192.168.1.50"; LinkSpeed = (U "1.0 Gbps (\u0110ang k\u1EBFt n\u1ED1i)") }
                )
            }
            Licenses = [ordered]@{
                WindowsLicense = [ordered]@{
                    ProductName = "Windows(R), Professional edition"; StatusText = (U "\u0110\u00C3 K\u00CDCH HO\u1EA0T B\u1EA2N QUY\u1EC0N (Licensed)")
                    Channel = (U "OEM Ch\u00EDnh h\u00E3ng (G\u1EAFn theo Mainboard)"); PartialKey = "XXXXX-XXXXX-XXXXX-XXXXX-3V66T"
                    BiosOemKey = (U "C\u00D3 KH\u00D3A B\u1EA2N QUY\u1EC0N OEM CH\u00CDNH H\u00C3NG NH\u00DANG TRONG BIOS (K\u1EBFt th\u00FAc: ...-3V66T)")
                    Assessment = (U "B\u1EA3n quy\u1EC1n Windows h\u1EE3p l\u1EC7, k\u00EDch ho\u1EA1t v\u0129nh vi\u1EC5n."); Tone = "Good"
                }
                OfficeLicense = [ordered]@{
                    Installed = $true; SuiteName = "Microsoft Office Home & Business 2021"
                    StatusText = (U "Office21HomeBusiness2021R_Retail | Key: ...-FXYTK | \u0110\u00C3 K\u00CDCH HO\u1EA0T B\u1EA2N QUY\u1EC0N (Licensed)")
                    Detail = (U "T\u1ED5ng s\u1ED1 gi\u1EA5y ph\u00E9p Office ghi nh\u1EADn: 1"); Tone = "Good"
                }
                SpecializedSoftware = @(
                    [ordered]@{ Software = "AutoCAD / Autodesk"; Status = (U "\u0110\u00E3 c\u00E0i \u0111\u1EB7t (1 phi\u00EAn b\u1EA3n) \u2014 Ch\u1EEF k\u00FD g\u1ED1c h\u1EE3p l\u1EC7"); Detail = (U "Autodesk AutoCAD 2025 | Ch\u1EEF k\u00FD s\u1ED1 H\u1EE2P L\u1EC6 (Autodesk, Inc.)"); Tone = "Good" }
                    [ordered]@{ Software = "WinRAR"; Status = (U "B\u1EA3n D\u00F9ng th\u1EED / \u0110\u00E1nh gi\u00E1 (Trial)"); Detail = (U "Ch\u01B0a c\u00F3 rarreg.key"); Tone = "Warn" }
                    [ordered]@{ Software = "Adobe (Acrobat / Creative Cloud)"; Status = (U "\u0110\u00E3 c\u00E0i \u0111\u1EB7t (1 \u1EE9ng d\u1EE5ng)"); Detail = "Adobe Acrobat Reader (Freeware)"; Tone = "Good" }
                    [ordered]@{ Software = "IDM (Internet Download Manager)"; Status = (U "\u0110\u00E3 \u0111\u0103ng k\u00FD Serial"); Detail = (U "IDMan.exe | Ch\u1EEF k\u00FD s\u1ED1 H\u1EE2P L\u1EC6 (Tonec Inc.)"); Tone = "Good" }
                )
                InstalledApps = @(
                    [ordered]@{ Name = "Autodesk AutoCAD 2025"; Version = "25.0"; Publisher = "Autodesk"; InstallDate = "02/12/2026"; SignatureLabel = (U "Ch\u1EEF k\u00FD s\u1ED1 H\u1EE2P L\u1EC6 (Autodesk, Inc.)"); IsTampered = $false; Tone = "Good" }
                )
                TotalAppsCount = 1; SignedAppsCount = 1; UnsignedAppsCount = 0; TamperedAppsCount = 0; BlockedHosts = @()
            }
            Security = $scanRes
        }

        $Script:AuditCache.System      = $null
        $Script:AuditCache.Cpu         = $null
        $Script:AuditCache.Board       = $null
        $Script:AuditCache.Ram         = $null
        $Script:AuditCache.Storage     = $null
        $Script:AuditCache.Gpu         = $null
        $Script:AuditCache.Peripherals = $null
        $Script:AuditCache.Licenses    = $null
        $Script:AuditCache.Security    = $null

        $docxPath = Join-Path $sandbox "Test_NghiemThu_Report.docx"
        $generatedPath = Export-AuditWordDocx -TargetFilePath $docxPath -Mock $mockBundle
        $docxExists = (Test-Path -LiteralPath $generatedPath) -and ((Get-Item -LiteralPath $generatedPath).Length -gt 4096)
        Assert-Test "10. Word (.docx) OpenXML file generated cleanly (>4 KB)" $docxExists "File missing or empty: $generatedPath"

        # Inspect ZIP entries & XML validity inside .docx
        $zf = [System.IO.Compression.ZipFile]::OpenRead($generatedPath)
        try {
            $entryNames = @($zf.Entries | ForEach-Object { $_.FullName })
            $hasAllParts = (
                ($entryNames -contains "[Content_Types].xml") -and
                ($entryNames -contains "word/document.xml") -and
                ($entryNames -contains "word/footer1.xml") -and
                ($entryNames -contains "word/header1.xml") -and
                ($entryNames -contains "word/styles.xml")
            )
            Assert-Test "11. Word (.docx) contains complete OpenXML parts (document/header/footer/styles)" $hasAllParts ("Entries: " + ($entryNames -join ", "))

            $docStream = $zf.GetEntry("word/document.xml").Open()
            $srDoc     = New-Object System.IO.StreamReader($docStream, [System.Text.Encoding]::UTF8)
            $docXmlStr = $srDoc.ReadToEnd()
            $srDoc.Dispose(); $docStream.Dispose()

            $ftrStream = $zf.GetEntry("word/footer1.xml").Open()
            $srFtr     = New-Object System.IO.StreamReader($ftrStream, [System.Text.Encoding]::UTF8)
            $ftrXmlStr = $srFtr.ReadToEnd()
            $srFtr.Dispose(); $ftrStream.Dispose()

            $appStream = $zf.GetEntry("docProps/app.xml").Open()
            $srApp     = New-Object System.IO.StreamReader($appStream, [System.Text.Encoding]::UTF8)
            $appXmlStr = $srApp.ReadToEnd()
            $srApp.Dispose(); $appStream.Dispose()

            $xmlDoc = New-Object System.Xml.XmlDocument
            $xmlDoc.LoadXml($docXmlStr)
            $xmlFtr = New-Object System.Xml.XmlDocument
            $xmlFtr.LoadXml($ftrXmlStr)

            $hasCopyInFooter = $ftrXmlStr.Contains($expectedCopy)
            $hasGpu12Gb      = $docXmlStr.Contains("NVIDIA GeForce RTX 3060") -and $docXmlStr.Contains("12.00 GB")
            $noRawUnicodeEsc = ($docXmlStr -notmatch '\\u[0-9A-Fa-f]{4}') -and ($ftrXmlStr -notmatch '\\u[0-9A-Fa-f]{4}')
            $noDisciplineTag = ($docXmlStr -notmatch '(?i)(DISCIPLINE|RINPC-AUDIT|CLAUDE\.md)') -and ($appXmlStr -notmatch '(?i)RinPC-Audit')
            Assert-Test "12. Word (.docx) XML valid, embeds Copyright + 12GB GPU, 0 raw \uXXXX & 0 DISCIPLINE/RINPC-AUDIT tags" ($hasCopyInFooter -and $hasGpu12Gb -and $noRawUnicodeEsc -and $noDisciplineTag) "XML content check failed"

            Enable-Win32ConsoleUtf8AndFont -CompileOnly
            $win32Type = ("RinWin32Console" -as [type])
            $fontStructType = ("RinWin32Console+CONSOLE_FONT_INFOEX" -as [type])
            $fontStructSize = 0
            if ($null -ne $fontStructType) {
                $fontStructSize = [System.Runtime.InteropServices.Marshal]::SizeOf([type]$fontStructType)
            }
            Assert-Test "13. Win32 CONSOLE_FONT_INFOEX C# P/Invoke compiles cleanly & struct size == 84 bytes" (($null -ne $win32Type) -and ($fontStructSize -eq 84)) "StructSize=$fontStructSize"
        } finally {
            $zf.Dispose()
        }
    } catch {
        Write-Host "  [FAIL] Unexpected exception in SelfTest: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "         At: $($_.InvocationInfo.PositionMessage)" -ForegroundColor Red
        $Script:SelfTestFailed++
    } finally {
        if (Test-Path -LiteralPath $sandbox) {
            Remove-Item -LiteralPath $sandbox -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    # Tests 14-17: Software Uninstaller safety (pure functions on mocked registry, 0 real execution)
    try {
        $mk = @(
            (New-UninstallEntry -Name "AutoCAD 2018 - English" -Publisher "Autodesk" -UninstallString '"C:\Program Files\Autodesk\AutoCAD 2018\Setup\Setup.exe" /P {28B89EEF-1001-0000-0102-CF3F3A09B77D}' -RegistryPath "HKLM64\AutoCAD 2018"),
            (New-UninstallEntry -Name "Autodesk AutoCAD 2024" -Publisher "Autodesk, Inc." -UninstallString '"C:\Program Files\Autodesk\AdODIS\V1\Installer.exe" -i uninstall --trigger_point system -m "C:\ProgramData\Autodesk\ODIS\metadata\{X}\bundleManifest.xml"' -RegistryPath "HKLM64\ACAD2024"),
            (New-UninstallEntry -Name "Autodesk Genuine Service" -Publisher "Autodesk" -UninstallString 'MsiExec.exe /X{11111111-2222-3333-4444-555555555555}' -WindowsInstaller 1 -KeyName "{11111111-2222-3333-4444-555555555555}" -RegistryPath "HKLM64\{11111111-2222-3333-4444-555555555555}"),
            (New-UninstallEntry -Name "Foxit PDF Reader" -Publisher "Foxit Software Inc." -UninstallString '"C:\Program Files (x86)\Foxit Software\Foxit PDF Reader\unins000.exe"' -RegistryPath "HKLM32\Foxit_is1"),
            (New-UninstallEntry -Name "McAfee LiveSafe" -Publisher "McAfee, LLC" -UninstallString '"C:\Program Files\McAfee\MSC\mcuihost.exe" /body:misp://MSCJsRes.dll::uninstall.html /id:uninstall' -RegistryPath "HKLM64\MSC"),
            (New-UninstallEntry -Name "Adobe Photoshop 2024" -Publisher "Adobe Inc." -UninstallString '"C:\Program Files (x86)\Common Files\Adobe\Adobe Desktop Common\HDBox\Uninstaller.exe" --uninstall=1 --sapCode=PHSP --productVersion=25.0 --productPlatform=win64 --productAdobeCode={PHSP-25.0-64-ADBEADBEADBEADBEADBEA} --productName="Photoshop" --mode=0' -RegistryPath "HKLM32\PHSP_25_0"),
            (New-UninstallEntry -Name "Microsoft 365 Apps for business - vi-vn" -Publisher "Microsoft Corporation" -UninstallString '"C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe" scenario=install scenariosubtype=ARP sourcetype=None productstoremove=O365BusinessRetail.16_vi-vn_x-none culture=vi-vn version.16=16.0' -RegistryPath "HKLM64\O365BusinessRetail - vi-vn"),
            (New-UninstallEntry -Name "Armoury Crate" -Publisher "ASUSTeK COMPUTER INC." -UninstallString '"C:\Program Files\ASUS\ARMOURY CRATE\uninstall.exe"' -RegistryPath "HKLM64\ArmouryCrate"),
            (New-UninstallEntry -Name "Microsoft Visual C++ 2015-2022 Redistributable (x64)" -Publisher "Microsoft Corporation" -UninstallString '"C:\ProgramData\Package Cache\{X}\VC_redist.x64.exe" /uninstall' -RegistryPath "HKLM32\VC"),
            (New-UninstallEntry -Name "Microsoft .NET Runtime - 8.0.11 (x64)" -Publisher "Microsoft Corporation" -UninstallString 'MsiExec.exe /X{22222222-2222-3333-4444-555555555555}' -WindowsInstaller 1 -RegistryPath "HKLM64\NET"),
            (New-UninstallEntry -Name "Microsoft Edge WebView2 Runtime" -Publisher "Microsoft Corporation" -UninstallString '"C:\Program Files (x86)\Microsoft\EdgeWebView\Application\131.0\Installer\setup.exe" --uninstall --msedgewebview --system-level' -RegistryPath "HKLM32\WebView2"),
            (New-UninstallEntry -Name "NVIDIA Graphics Driver 566.36" -Publisher "NVIDIA Corporation" -UninstallString '"C:\Windows\SysWOW64\RunDll32.EXE" "C:\Program Files\NVIDIA Corporation\Installer2\InstallerCore\NVI2.DLL",UninstallPackage Display.Driver' -RegistryPath "HKLM64\NVDrv"),
            (New-UninstallEntry -Name "Realtek Audio Driver" -Publisher "Realtek Semiconductor Corp." -UninstallString '"C:\Program Files (x86)\InstallShield Installation Information\{X}\Setup.exe" -remove' -RegistryPath "HKLM32\RTK"),
            (New-UninstallEntry -Name "Intel(R) Management Engine Components" -Publisher "Intel Corporation" -UninstallString '"C:\Program Files (x86)\Intel\Intel(R) Management Engine Components\Uninstall\setup.exe" -uninstall' -RegistryPath "HKLM32\IME"),
            (New-UninstallEntry -Name "Windows Defender Antivirus Platform" -Publisher "Microsoft Corporation" -UninstallString 'MsiExec.exe /X{33333333-2222-3333-4444-555555555555}' -WindowsInstaller 1 -RegistryPath "HKLM64\WD"),
            (New-UninstallEntry -Name "Bkav CA Token Manager" -Publisher "Bkav Corporation" -UninstallString '"C:\Program Files\BkavCA\uninstall.exe"' -RegistryPath "HKLM32\BkavCA"),
            (New-UninstallEntry -Name "ABBYY Lingvo x6" -Publisher "ABBYY" -UninstallString 'MsiExec.exe /X{44444444-2222-3333-4444-555555555555}' -WindowsInstaller 1 -RegistryPath "HKLM32\Lingvo"),
            (New-UninstallEntry -Name "Microsoft Office 2010 Primary Interop Assemblies" -Publisher "Microsoft Corporation" -UninstallString 'MsiExec.exe /X{55555555-2222-3333-4444-555555555555}' -WindowsInstaller 1 -RegistryPath "HKLM32\PIA"),
            (New-UninstallEntry -Name "Comodo Dragon" -Publisher "COMODO" -UninstallString '"C:\Program Files\Comodo\Dragon\uninstall.exe"' -RegistryPath "HKLM32\Dragon")
        )
        $allPicked = @()
        foreach ($cid in @(1, 2, 3, 4, 6, 7, 8)) { $allPicked += @(Get-UninstallCandidates -Entries $mk -CategoryId $cid | ForEach-Object { $_.Name }) }
        $protectedLeak = @($allPicked | Where-Object { $_ -match '(Visual C\+\+|\.NET|WebView2|Graphics Driver|Realtek|Management Engine|Defender|Bkav CA|Lingvo|Interop|Comodo Dragon)' })
        $mustHave = @("AutoCAD 2018 - English", "Autodesk AutoCAD 2024", "Autodesk Genuine Service", "Foxit PDF Reader", "McAfee LiveSafe", "Adobe Photoshop 2024", "Microsoft 365 Apps for business - vi-vn", "Armoury Crate")
        $missing = @($mustHave | Where-Object { $allPicked -notcontains $_ })
        $mkRevit = $mk + @(New-UninstallEntry -Name "Autodesk Revit 2024" -Publisher "Autodesk" -UninstallString '"C:\x\Installer.exe"' -RegistryPath "HKLM64\Revit")
        $sharedKept = (@(Get-UninstallCandidates -Entries $mkRevit -CategoryId 1 | Where-Object { $_.Name -eq "Autodesk Genuine Service" }).Count -eq 0)
        $noAcad = @($mk | Where-Object { $_.Name -notmatch 'AutoCAD' })
        $sharedKept = $sharedKept -and (@(Get-UninstallCandidates -Entries $noAcad -CategoryId 1).Count -eq 0)
        Assert-Test "14. Uninstaller deny-list protects VC++/.NET/WebView2/Drivers/Defender/Bkav CA Token & detects 8/8 targets (Autodesk shared rules)" (($protectedLeak.Count -eq 0) -and ($missing.Count -eq 0) -and $sharedKept) ("Leak: " + ($protectedLeak -join "; ") + " | Missing: " + ($missing -join "; ") + " | SharedKept=$sharedKept")

        $cMsi  = New-UninstallCommand $mk[2]
        $cInno = New-UninstallCommand $mk[3]
        $cOdis = New-UninstallCommand $mk[1]
        $cHd   = New-UninstallCommand $mk[5]
        $cC2r  = New-UninstallCommand $mk[6]
        $cMcA  = New-UninstallCommand $mk[4]
        $cNsis = New-UninstallCommand $mk[7]
        $cmdOk = (
            ($cMsi.FilePath -eq "msiexec.exe") -and ($cMsi.Arguments -eq "/x {11111111-2222-3333-4444-555555555555} /qn /norestart") -and
            ($cInno.Method -eq "InnoSetup") -and ($cInno.Arguments -match '/VERYSILENT /SUPPRESSMSGBOXES /NORESTART') -and ($cInno.FilePath -match 'unins000\.exe$') -and
            ($cOdis.Method -eq "AutodeskODIS") -and ($cOdis.Arguments.StartsWith("-q -i uninstall")) -and
            ($cHd.Method -eq "AdobeHDBox") -and ($cHd.Arguments -eq "--uninstall=1 --sapCode=PHSP --baseVersion=25.0 --platform=win64 --deleteUserPreferences=false") -and
            ($cC2r.Method -eq "OfficeC2R") -and ($cC2r.Arguments.EndsWith("DisplayLevel=False")) -and
            ($cMcA.Silent -eq $false) -and ($cMcA.FilePath -match 'mcuihost\.exe$') -and
            ($cNsis.Method -eq "NSIS") -and ($cNsis.Arguments -eq "/S")
        )
        Assert-Test "15. Uninstall command builder: MSI / Inno / Autodesk ODIS / Adobe HDBox / Office C2R / NSIS / interactive fallback" $cmdOk ("MSI=[$($cMsi.Arguments)] INNO=[$($cInno.Arguments)] ODIS=[$($cOdis.Arguments)] HD=[$($cHd.Arguments)] C2R=[$($cC2r.Method)] NSIS=[$($cNsis.Arguments)]")

        $roots = @("C:\Program Files", "C:\Program Files (x86)", "C:\ProgramData")
        $prot  = @("C:\Windows", "C:\Users\nv\Documents", "C:\Users\nv\Desktop", "C:\Program Files\Common Files")
        $guardOk = (
            (Test-SafeWindowsOldPath -Path "C:\Windows.old" -SystemDrive "C:" -SystemRoot "C:\Windows") -and
            (-not (Test-SafeWindowsOldPath -Path "C:\Windows" -SystemDrive "C:" -SystemRoot "C:\Windows")) -and
            (-not (Test-SafeWindowsOldPath -Path "C:\" -SystemDrive "C:" -SystemRoot "C:\Windows")) -and
            (-not (Test-SafeWindowsOldPath -Path "D:\Windows.old" -SystemDrive "C:" -SystemRoot "C:\Windows")) -and
            (-not (Test-SafeWindowsOldPath -Path "C:\Windows.old\..\Windows" -SystemDrive "C:" -SystemRoot "C:\Windows")) -and
            (Test-SafeLeftoverPath -Path "C:\Program Files (x86)\Foxit Software\Foxit PDF Reader" -AllowedRoots $roots -ProtectedPaths $prot) -and
            (-not (Test-SafeLeftoverPath -Path "C:\Program Files" -AllowedRoots $roots -ProtectedPaths $prot)) -and
            (-not (Test-SafeLeftoverPath -Path "C:\Program Files\Adobe" -AllowedRoots $roots -ProtectedPaths $prot)) -and
            (-not (Test-SafeLeftoverPath -Path "C:\Program Files\Common Files\Adobe\X" -AllowedRoots $roots -ProtectedPaths $prot)) -and
            (-not (Test-SafeLeftoverPath -Path "C:\Users\nv\Documents\BanVe" -AllowedRoots $roots -ProtectedPaths $prot)) -and
            (-not (Test-SafeLeftoverPath -Path "C:\Windows\System32" -AllowedRoots $roots -ProtectedPaths $prot)) -and
            (-not (Test-SafeLeftoverPath -Path "C:\Program Files\Foxit\..\..\Windows" -AllowedRoots $roots -ProtectedPaths $prot)) -and
            (-not (Test-SafeLeftoverPath -Path "C:\Program Files\COMMON~1\Adobe" -AllowedRoots $roots -ProtectedPaths $prot)) -and
            (-not (Test-SafeLeftoverPath -Path "C:\Program Files\Adobe." -AllowedRoots $roots -ProtectedPaths $prot)) -and
            (-not (Test-SafeLeftoverPath -Path "C:\Program Files\Microsoft Office" -AllowedRoots $roots -ProtectedPaths $prot)) -and
            (-not (Test-SafeLeftoverPath -Path "C:\Program Files (x86)\Foxit Software" -AllowedRoots $roots -ProtectedPaths $prot)) -and
            (Test-PathIsUnderOrEqual "\\?\C:\Program Files\Foxit Software\Editor" "C:\Program Files\Foxit Software")
        )
        Assert-Test "16. Path guards: Windows.old exact-match only & leftover cleanup never touches system / vendor-root / user-data / 8.3 / \\?\ paths" $guardOk "Path guard mismatch"

        $Script:UninstallExecCount = 0
        $dryPlan = @(New-UninstallPlan -Entries $mk -Categories @(1, 4, 7) -WindowsOldPath "C:\Windows.old" -WindowsOldExists $true)
        $dryRes = @(Invoke-UninstallPlan -Plan $dryPlan -DryRun 6>$null)
        $confOk = (
            (-not (Test-UninstallConfirmation -FirstAnswer "N" -SecondAnswer "" -NeedSecond $false)) -and
            (-not (Test-UninstallConfirmation -FirstAnswer "" -SecondAnswer "" -NeedSecond $false)) -and
            (Test-UninstallConfirmation -FirstAnswer "y" -SecondAnswer "" -NeedSecond $false) -and
            (-not (Test-UninstallConfirmation -FirstAnswer "Y" -SecondAnswer "" -NeedSecond $true)) -and
            (-not (Test-UninstallConfirmation -FirstAnswer "Y" -SecondAnswer "XOAA" -NeedSecond $true)) -and
            (Test-UninstallConfirmation -FirstAnswer "Y" -SecondAnswer "xoa" -NeedSecond $true) -and
            ($dryPlan.Count -eq 5) -and ($dryRes.Count -eq 5) -and ($Script:UninstallExecCount -eq 0)
        )
        Assert-Test "17. Y/N + second XOA confirmation gate & dry-run plan executes 0 real uninstall processes" $confOk ("Plan=$($dryPlan.Count) Res=$($dryRes.Count) Exec=$($Script:UninstallExecCount)")
    } catch {
        Write-Host "  [FAIL] Unexpected exception in Uninstaller SelfTest: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "         At: $($_.InvocationInfo.PositionMessage)" -ForegroundColor Red
        $Script:SelfTestFailed++
    }

    Write-Host ""
    if ($Script:SelfTestFailed -eq 0 -and $Script:SelfTestPassed -ge 17) {
        Write-Host "  ==> ALL SELF-TESTS PASSED ($($Script:SelfTestPassed)/$($Script:SelfTestPassed)) - 0 ERRORS!" -ForegroundColor Green
        return 0
    } else {
        Write-Host "  ==> SELF-TEST FAILED ($($Script:SelfTestFailed) failed, $($Script:SelfTestPassed) passed)!" -ForegroundColor Red
        return 1
    }
}

# ---------------------------------------------------------------------------
# 12. INTERACTIVE MENU & COMMAND-LINE EXECUTION DISPATCHER
# ---------------------------------------------------------------------------
function Invoke-SelectedOption {
    param(
        [string]$Choice,
        [switch]$FromInteractiveMenu
    )
    $norm = $Choice.Trim().ToUpperInvariant()

    # Check if option benefits strongly from Admin privileges when AutoElevate is set
    if ($AutoElevate -and (-not (Test-IsAdministrator)) -and $Script:IsWindowsOs) {
        if ($norm -in @("4", "5", "6", "7", "LICENSEAUDIT", "SECURITYQUICK", "SECURITYDEEP", "FULLALL")) {
            $elevated = Request-AdminElevation -ResumeMode $Choice -ResumeExportWord:$ExportWord
            if ($elevated) { return "EXIT_AFTER_ELEVATE" }
        }
    }

    switch ($norm) {
        { $_ -in @("1", "HARDWAREFULL") } {
            Show-HardwareOverviewReport -Scope "Full"
        }
        { $_ -in @("2", "COREUPGRADE") } {
            Show-HardwareOverviewReport -Scope "CoreUpgrade"
        }
        { $_ -in @("3", "STORAGEGPUDEVICES") } {
            Show-HardwareOverviewReport -Scope "StorageGpuDevices"
        }
        { $_ -in @("4", "LICENSEAUDIT") } {
            Show-LicenseAuditReport
        }
        { $_ -in @("5", "SECURITYQUICK") } {
            Show-SecurityAuditReport -ScanMode "Quick" -InteractivePrompt:$FromInteractiveMenu
        }
        { $_ -in @("6", "SECURITYDEEP") } {
            Show-SecurityAuditReport -ScanMode "Deep" -InteractivePrompt:$FromInteractiveMenu
        }
        { $_ -in @("7", "FULLALL") } {
            Show-HardwareOverviewReport -Scope "Full"
            Show-LicenseAuditReport
            Show-SecurityAuditReport -ScanMode "Quick" -InteractivePrompt:$FromInteractiveMenu
        }
        { $_ -in @("8", "EXPORTWORD") } {
            $shouldOpen = ($OpenReport -or $FromInteractiveMenu)
            [void](Export-AuditWordDocx -TargetFilePath $OutputPath -AutoOpen:$shouldOpen)
        }
        { $_ -in @("9", "UNINSTALL") } {
            if ($Script:IsWindowsOs -and (-not (Test-IsAdministrator))) {
                Write-Host (U "  [*] G\u1EE1 c\u00E0i \u0111\u1EB7t ph\u1EA7n m\u1EC1m b\u1EAFt bu\u1ED9c quy\u1EC1n Administrator - \u0111ang y\u00EAu c\u1EA7u n\u00E2ng quy\u1EC1n (UAC)...") -ForegroundColor Cyan
                $okUn = Request-AdminElevation -ResumeMode "9"
                if ($okUn) { return "EXIT_AFTER_ELEVATE" }
                Write-Host (U "  [!] Kh\u00F4ng c\u00F3 quy\u1EC1n Administrator - kh\u00F4ng th\u1EC3 g\u1EE1 c\u00E0i \u0111\u1EB7t.") -ForegroundColor Yellow
            } else {
                Start-UninstallWizard
            }
        }
        "A" {
            if (Test-IsAdministrator) {
                Write-Host (U "  [OK] Phi\u00EAn hi\u1EC7n t\u1EA1i \u0110\u00C3 \u1EDE QUY\u1EC0N ADMINISTRATOR CAO NH\u1EA4T!") -ForegroundColor Green
            } else {
                $ok = Request-AdminElevation -ResumeMode "Interactive"
                if ($ok) { return "EXIT_AFTER_ELEVATE" }
            }
        }
        default {
            Write-Host (U "  [!] L\u1EF1a ch\u1ECDn kh\u00F4ng h\u1EE3p l\u1EC7: '$Choice'") -ForegroundColor Yellow
        }
    }

    if ($ExportWord -and $norm -notin @("8", "EXPORTWORD", "9", "UNINSTALL", "A")) {
        [void](Export-AuditWordDocx -TargetFilePath $OutputPath -AutoOpen:$OpenReport)
    }
    return "CONTINUE"
}

function Clear-ConsoleIfInteractive {
    try {
        if ([Environment]::UserInteractive -and (-not [Console]::IsInputRedirected) -and (-not [Console]::IsOutputRedirected)) {
            Clear-Host
        }
    } catch {
    }
}

function Start-InteractiveMenu {
    while ($true) {
        Clear-ConsoleIfInteractive
        Show-AppBanner
        Write-Host ""
        Write-Host (U "  CH\u1ECCN CH\u1EBE \u0110\u1ED8 KI\u1EC2M TRA & NGHI\u1EC6M THU M\u00C1Y T\u00CDNH:") -ForegroundColor Cyan
        Write-Host (U "  \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500") -ForegroundColor DarkGray
        Write-Host (U "   [1] Nghi\u1EC7m thu Ph\u1EA7n c\u1EE9ng To\u00E0n di\u1EC7n (M\u00E1y, CPU, Mainboard, RAM, \u1ED4 c\u1EE9ng, Card \u0110\u1ED3 h\u1ECDa, M\u00E0n h\u00ECnh, Ngo\u1EA1i vi)") -ForegroundColor White
        Write-Host (U "   [2] Ki\u1EC3m tra Chuy\u00EAn s\u00E2u CPU, Mainboard, RAM & Kh\u1EA3 n\u0103ng H\u1ED7 tr\u1EE3 N\u00E2ng c\u1EA5p (\u0110\u1EDDi Chip, RAM T\u1ED1i thi\u1EC3u/T\u1ED1i \u0111a)") -ForegroundColor White
        Write-Host (U "   [3] Ki\u1EC3m tra \u1ED4 c\u1EE9ng (S.M.A.R.T), Card \u0110\u1ED3 h\u1ECDa (Onboard/Share/R\u1EDDi) & Thi\u1EBFt b\u1ECB Ngo\u1EA1i vi (Ph\u00EDm, Chu\u1ED9t, Loa...)") -ForegroundColor White
        Write-Host (U "   [4] Ki\u1EC3m tra B\u1EA3n quy\u1EC1n To\u00E0n di\u1EC7n (Windows, Office, AutoCAD, WinRAR, Adobe, IDM & M\u1ECDi ph\u1EA7n m\u1EC1m trong m\u00E1y)") -ForegroundColor Yellow
        Write-Host (U "   [5] Qu\u00E9t Nhanh Virus / Hack Tools / Crack / Kh\u1EDFi \u0111\u1ED9ng ng\u1EA7m & L\u1ED7 h\u1ED5ng Mi\u1EC5n qu\u00E9t Windows Defender") -ForegroundColor Yellow
        Write-Host (U "   [6] Qu\u00E9t S\u00E2u To\u00E0n b\u1ED9 \u1ED4 \u0111\u0129a (Full Disk Deep Scan \u2014 Quy\u1EC1n h\u1EA1n cao nh\u1EA5t + Link t\u1EDBi File & L\u1EC7nh d\u1ECDn d\u1EB9p)") -ForegroundColor Red
        Write-Host (U "   [7] CH\u1EA0Y T\u1EA4T C\u1EA2 T\u1ED4NG H\u1EE2P A-Z (Ph\u1EA7n c\u1EE9ng [1] + B\u1EA3n quy\u1EC1n [4] + Qu\u00E9t B\u1EA3o m\u1EADt [5])") -ForegroundColor Green
        Write-Host (U "   [8] Xu\u1EA5t Bi\u00EAn b\u1EA3n Nghi\u1EC7m thu Ho\u00E0n ch\u1EC9nh ra File Microsoft Word (.DOCX \u2014 Xem & In nghi\u1EC7m thu ngay)") -ForegroundColor Cyan
        Write-Host (U "   [9] G\u1EE0 C\u00C0I \u0110\u1EB6T S\u1EA0CH PH\u1EA6N M\u1EC0M (AutoCAD, Photoshop, Office, PDF, Windows.old, Adobe CC, Di\u1EC7t virus, Ti\u1EC7n \u00EDch h\u00E3ng, Edge/Copilot/OneDrive)") -ForegroundColor Red
        Write-Host (U "  \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500") -ForegroundColor DarkGray
        $isAdminNow = Test-IsAdministrator
        if ((-not $isAdminNow) -and $Script:IsWindowsOs) {
            Write-Host (U "   [A] N\u00E2ng l\u00EAn Quy\u1EC1n h\u1EA1n Cao nh\u1EA5t (Run as Administrator + SeBackupPrivilege)") -ForegroundColor Magenta
        }
        Write-Host (U "   [0] Tho\u00E1t ch\u01B0\u01A1ng tr\u00ECnh") -ForegroundColor Gray
        Write-Host ""

        $promptText = U "  Nh\u1EADp s\u1ED1 t\u00F9y ch\u1ECDn (0-9)"
        if ((-not $isAdminNow) -and $Script:IsWindowsOs) {
            $promptText = U "  Nh\u1EADp s\u1ED1 t\u00F9y ch\u1ECDn (0-9 ho\u1EB7c A)"
        }
        $pick = Read-Host $promptText
        if ([string]::IsNullOrWhiteSpace($pick)) { continue }
        $pickTrim = $pick.Trim()
        if ($pickTrim -in @("0", "Q", "q", "exit", "quit")) {
            Write-Host ""
            Write-Host ("  " + $Script:CopyrightText) -ForegroundColor Yellow
            Write-Host (U "  \u0110\u00E3 \u0111\u00F3ng c\u00F4ng c\u1EE5 ki\u1EC3m tra m\u00E1y t\u00EDnh. Xin c\u1EA3m \u01A1n!") -ForegroundColor Cyan
            break
        }

        $state = Invoke-SelectedOption -Choice $pickTrim -FromInteractiveMenu
        if ($state -eq "EXIT_AFTER_ELEVATE") {
            break
        }

        Write-Host ""
        if ($pickTrim -notin @("8", "9", "A", "a")) {
            $expNow = Read-Host (U "  B\u1EA1n c\u00F3 mu\u1ED1n xu\u1EA5t ngay k\u1EBFt qu\u1EA3 ra Bi\u00EAn b\u1EA3n Microsoft Word (.docx) kh\u00F4ng? (Y = Xu\u1EA5t Word / Enter = Quay l\u1EA1i Menu)")
            if ($expNow -match '^[Yy]') {
                [void](Export-AuditWordDocx -TargetFilePath $OutputPath -AutoOpen)
                [void](Read-Host (U "  Nh\u1EA5n ph\u00EDm Enter \u0111\u1EC3 quay l\u1EA1i Menu ch\u00EDnh"))
            }
        } else {
            [void](Read-Host (U "  Nh\u1EA5n ph\u00EDm Enter \u0111\u1EC3 quay l\u1EA1i Menu ch\u00EDnh"))
        }
    }
}

# ---------------------------------------------------------------------------
# ENTRYPOINT
# ---------------------------------------------------------------------------
if ($SelfTest) {
    $exitCode = Invoke-RinPcSelfTest
    exit $exitCode
}

if ($Mode -eq "Interactive") {
    Start-InteractiveMenu
} else {
    Show-AppBanner
    $res = Invoke-SelectedOption -Choice $Mode
    # After a UAC resume into [9], return to the main menu instead of closing the elevated window
    if ($Script:IsWindowsOs -and ($Mode -in @("9", "Uninstall")) -and ($res -ne "EXIT_AFTER_ELEVATE")) {
        Start-InteractiveMenu
    }
}
