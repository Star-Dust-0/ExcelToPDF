# Screenshot the app's own window, cropped out of the screen.
# The process is made DPI aware first, otherwise GetWindowRect returns scaled
# coordinates and the crop is off on a scaled desktop.
param(
  [Parameter(Mandatory = $true)][int]$AppProcessId,
  [Parameter(Mandatory = $true)][string]$OutFile
)

Add-Type -AssemblyName System.Drawing
Add-Type @"
using System;
using System.Runtime.InteropServices;
public class WindowRect {
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left; public int Top; public int Right; public int Bottom; }
}
"@

[void][WindowRect]::SetProcessDPIAware()

$process = Get-Process -Id $AppProcessId
$process.Refresh()
$handle = $process.MainWindowHandle
if ($handle -eq [IntPtr]::Zero) { throw 'The app has no window to capture' }
[void][WindowRect]::SetForegroundWindow($handle)
Start-Sleep -Milliseconds 900

$rect = New-Object WindowRect+RECT
if (-not [WindowRect]::GetWindowRect($handle, [ref]$rect)) { throw 'Could not read the window size' }
$width = $rect.Right - $rect.Left
$height = $rect.Bottom - $rect.Top
if ($width -le 0 -or $height -le 0) { throw "Bad window size: ${width}x${height}" }
Write-Host "Window at $($rect.Left),$($rect.Top) size ${width}x${height}"

$bitmap = New-Object System.Drawing.Bitmap $width, $height
$graphics = [System.Drawing.Graphics]::FromImage($bitmap)
$graphics.CopyFromScreen($rect.Left, $rect.Top, 0, 0, (New-Object System.Drawing.Size $width, $height))
$bitmap.Save($OutFile, [System.Drawing.Imaging.ImageFormat]::Png)
$graphics.Dispose()
$bitmap.Dispose()
Write-Host "Saved $OutFile"
