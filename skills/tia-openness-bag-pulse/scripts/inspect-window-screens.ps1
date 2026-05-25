$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Windows.Forms

Add-Type @"
using System;
using System.Text;
using System.Runtime.InteropServices;

public class Win32WindowScan {
  public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

  [DllImport("user32.dll")]
  public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

  [DllImport("user32.dll")]
  public static extern bool IsWindowVisible(IntPtr hWnd);

  [DllImport("user32.dll")]
  public static extern bool IsIconic(IntPtr hWnd);

  [DllImport("user32.dll")]
  public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

  [DllImport("user32.dll")]
  public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

  [DllImport("user32.dll")]
  public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

  public struct RECT {
    public int Left;
    public int Top;
    public int Right;
    public int Bottom;
  }
}
"@

function Get-ScreenForPoint {
  param([int]$X, [int]$Y)
  foreach ($screen in [System.Windows.Forms.Screen]::AllScreens) {
    $b = $screen.Bounds
    if ($X -ge $b.Left -and $X -lt $b.Right -and $Y -ge $b.Top -and $Y -lt $b.Bottom) {
      return $screen.DeviceName
    }
  }
  return "<outside-all-screens>"
}

Write-Output "SCREENS"
foreach ($screen in [System.Windows.Forms.Screen]::AllScreens) {
  $b = $screen.Bounds
  $w = $screen.WorkingArea
  Write-Output ("Screen={0}|Primary={1}|Bounds=({2},{3},{4},{5})|WorkingArea=({6},{7},{8},{9})" -f `
    $screen.DeviceName, $screen.Primary, $b.X, $b.Y, $b.Width, $b.Height, $w.X, $w.Y, $w.Width, $w.Height)
}

$windows = New-Object System.Collections.Generic.List[object]
$callback = [Win32WindowScan+EnumWindowsProc]{
  param([IntPtr]$hWnd, [IntPtr]$lParam)

  if (-not [Win32WindowScan]::IsWindowVisible($hWnd)) { return $true }

  $titleBuilder = New-Object System.Text.StringBuilder 1024
  [void][Win32WindowScan]::GetWindowText($hWnd, $titleBuilder, $titleBuilder.Capacity)
  $title = $titleBuilder.ToString()
  if ([string]::IsNullOrWhiteSpace($title)) { return $true }

  $pidValue = [uint32]0
  [void][Win32WindowScan]::GetWindowThreadProcessId($hWnd, [ref]$pidValue)
  $proc = $null
  try { $proc = Get-Process -Id ([int]$pidValue) -ErrorAction Stop } catch {}
  if (-not $proc) { return $true }

  $rect = New-Object Win32WindowScan+RECT
  if (-not [Win32WindowScan]::GetWindowRect($hWnd, [ref]$rect)) { return $true }
  $width = $rect.Right - $rect.Left
  $height = $rect.Bottom - $rect.Top
  if ($width -le 0 -or $height -le 0) { return $true }

  $cx = [int](($rect.Left + $rect.Right) / 2)
  $cy = [int](($rect.Top + $rect.Bottom) / 2)
  $screenName = Get-ScreenForPoint -X $cx -Y $cy

  $interesting = ($proc.ProcessName -match 'Portal|Siemens|Hmi|WinCC|Codex|PowerShell|WindowsTerminal|Code|OpenAI') -or
                 ($title -match 'TIA|Portal|WinCC|VB|Script|DATA_Auto_CSV|Codex|PowerShell')
  if ($interesting) {
    $windows.Add([pscustomobject]@{
      Process = $proc.ProcessName
      Pid = $proc.Id
      Title = $title
      Minimized = [Win32WindowScan]::IsIconic($hWnd)
      Left = $rect.Left
      Top = $rect.Top
      Right = $rect.Right
      Bottom = $rect.Bottom
      Width = $width
      Height = $height
      CenterX = $cx
      CenterY = $cy
      Screen = $screenName
    }) | Out-Null
  }

  return $true
}

[void][Win32WindowScan]::EnumWindows($callback, [IntPtr]::Zero)

Write-Output "WINDOWS"
$windows |
  Sort-Object Screen, Process, Title |
  ForEach-Object {
    "WindowProcess=$($_.Process)|Pid=$($_.Pid)|Screen=$($_.Screen)|Minimized=$($_.Minimized)|Rect=($($_.Left),$($_.Top),$($_.Right),$($_.Bottom))|Title=$($_.Title)"
  }
