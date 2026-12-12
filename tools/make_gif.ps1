# Make an animated GIF of the grid sheet: open ROS2Excel.xlsm visibly, press "start" (StartListen, the same
# timer path as the button), let real ROS 2 in WSL drive the turtle, capture the Excel window, join with ffmpeg.
# ASCII-only on purpose (PowerShell 5.1 + BOM-less file).
param(
    [string]$Out = 'docs\excel_turtle.gif',
    [double]$Seconds = 22,            # how long to capture
    [double]$SenderSeconds = 18,
    [string]$Sender = 'ros2_echo.sh',
    [double]$Fps = 8,
    [double]$Speed = 2,               # GIF plays this many times faster than real time
    [int]$Width = 720,
    [int]$WinW = 760, [int]$WinH = 820   # Excel window size in pixels
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
if (-not [IO.Path]::IsPathRooted($Out)) { $Out = [string](Join-Path (Get-Location) $Out) }
$book = [string](Join-Path $env:TEMP 'ros2excel_gif.xlsm')       # a copy outside OneDrive
Copy-Item (Join-Path $root 'ROS2Excel.xlsm') $book -Force
$frames = Join-Path $env:TEMP 'ros2excel_frames'
Remove-Item $frames -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory $frames | Out-Null

Add-Type -AssemblyName System.Drawing
Add-Type @"
using System; using System.Runtime.InteropServices;
public class Cap {
  [StructLayout(LayoutKind.Sequential)] public struct R { public int L, T, Rt, B; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out R r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int hh, bool repaint);
}
"@

$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false
$xl.Visible = $true
try {
    $wb = $xl.Workbooks.Open($book)
    $gridName = -join [char[]](0x65B9, 0x773C, 0x7D19)            # the grid sheet
    $ws = $wb.Worksheets.Item($gridName)
    $ws.Activate()
    $h = [IntPtr]$xl.Hwnd
    $xl.WindowState = -4143                                        # xlNormal
    [void][Cap]::MoveWindow($h, 40, 40, $WinW, $WinH, $true)
    $xl.DisplayFormulaBar = $false
    $xl.DisplayStatusBar = $false
    [void]$xl.ExecuteExcel4Macro('SHOW.TOOLBAR("Ribbon",False)')
    $xl.ActiveWindow.DisplayHeadings = $false
    $xl.ActiveWindow.DisplayWorkbookTabs = $false
    $used = $ws.UsedRange
    $used.Select()
    $xl.ActiveWindow.Zoom = $true                                  # fit the sheet to the window
    $ws.Range('CZ200').Select()                                    # keep the selection box out of the picture
    $xl.ActiveWindow.ScrollRow = 1; $xl.ActiveWindow.ScrollColumn = 1
    Start-Sleep -Milliseconds 800

    # Where the used range and the grid (B3:AS46) are, in pixels from the window's top-left
    $dpi = [Drawing.Graphics]::FromHwnd([IntPtr]::Zero).DpiX
    $z = $xl.ActiveWindow.Zoom / 100.0 * $dpi / 72.0
    $wr = New-Object Cap+R; [void][Cap]::GetWindowRect($h, [ref]$wr)
    $ox = $xl.ActiveWindow.PointsToScreenPixelsX(0) - $wr.L
    $oy = $xl.ActiveWindow.PointsToScreenPixelsY(0) - $wr.T
    function Px($rng) { $l = [int]($ox + $rng.Left * $z); $t = [int]($oy + $rng.Top * $z)
        @{ X = $l; Y = $t; W = [int]($rng.Width * $z) -band -2; H = [int]($rng.Height * $z) -band -2 } }
    $crop = Px $used
    $grid = Px $ws.Range('B3:AS46')
    $grid.X -= $crop.X; $grid.Y -= $crop.Y
    Write-Host "crop: $($crop.X),$($crop.Y) $($crop.W)x$($crop.H)   grid in crop: $($grid.X),$($grid.Y) $($grid.W)x$($grid.H)"

    $xl.Run('StartListen')
    $p = "$PSScriptRoot\$Sender" -replace '\\', '/'
    $p = '/mnt/' + $p.Substring(0, 1).ToLower() + $p.Substring(2)
    $py = Start-Process 'wsl.exe' -ArgumentList @('-d', 'Ubuntu', '--', 'bash', "`"$p`"", "$SenderSeconds") -PassThru -NoNewWindow `
        -RedirectStandardOutput (Join-Path $env:TEMP 'ros2excel_sender.txt') -RedirectStandardError (Join-Path $env:TEMP 'ros2excel_sender_err.txt')

    $n = 0; $period = 1000.0 / $Fps
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.ElapsedMilliseconds -lt $Seconds * 1000) {
        $r = New-Object Cap+R; [void][Cap]::GetWindowRect($h, [ref]$r)
        $bmp = New-Object Drawing.Bitmap(($r.Rt - $r.L), ($r.B - $r.T))
        $g = [Drawing.Graphics]::FromImage($bmp); $hdc = $g.GetHdc()
        [void][Cap]::PrintWindow($h, $hdc, 2)                      # PW_RENDERFULLCONTENT: works even if covered
        $g.ReleaseHdc($hdc); $g.Dispose()
        $bmp.Save((Join-Path $frames ('f{0:d5}.png' -f $n)), [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
        $n++
        $wait = [int](($n * $period) - $sw.ElapsedMilliseconds)
        if ($wait -gt 0) { Start-Sleep -Milliseconds $wait }
    }
    Write-Host "frames: $n"
    $py.WaitForExit()
    Get-Content (Join-Path $env:TEMP 'ros2excel_sender.txt') | Select-Object -Last 2 | ForEach-Object { Write-Host "  sender> $_" }
    for ($k = 0; $k -lt 10; $k++) {                                # COM can be refused while the timer runs
        try { $xl.Run('StopListen'); break } catch { Start-Sleep -Milliseconds 300 }
    }
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}

$ErrorActionPreference = 'Continue'          # ffmpeg writes its log to stderr
$rate = $Fps * $Speed
$pattern = Join-Path $frames 'f%05d.png'
$cropF = "crop=$($crop.W):$($crop.H):$($crop.X):$($crop.Y)"

# Skip the quiet start (ROS 2 in WSL takes a while to start and find Excel): the first time the grid changes,
# minus one second.
$fd = & ffmpeg -hide_banner -framerate $Fps -i $pattern -vf "$cropF,crop=$($grid.W):$($grid.H):$($grid.X):$($grid.Y),freezedetect=n=0.0005:d=0.5" -f null - 2>&1 |
    Select-String 'freeze_end: ([\d.]+)' | Select-Object -First 1
$start = 0
if ($fd) { $start = [math]::Max(0, [int](([double]$fd.Matches[0].Groups[1].Value - 1) * $Fps)) }
Write-Host "first movement at frame $start"

$vf = "$cropF,scale=${Width}:-1:flags=lanczos,split[a][b];[a]palettegen=stats_mode=diff[p];[b][p]paletteuse=dither=bayer:bayer_scale=4"
& ffmpeg -y -loglevel error -framerate $rate -start_number $start -i $pattern -vf $vf -loop 0 $Out
Copy-Item (Join-Path $frames ('f{0:d5}.png' -f ($n - 1))) (Join-Path $env:TEMP 'ros2excel_lastframe.png') -Force
Write-Host "gif: $Out  ($([math]::Round((Get-Item $Out).Length / 1KB)) KB)"
