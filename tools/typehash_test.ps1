# Lv6: check the pure-VBA SHA-256 and the RIHS01 type hashes against known values.
# ASCII-only on purpose (PowerShell 5.1 + BOM-less file).
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Open((Join-Path $root 'ROS2Excel.xlsm'))
    $sw = [Diagnostics.Stopwatch]::StartNew()
    Write-Host ($xl.Run('TypeHashSelfTest'))
    Write-Host ("elapsed: {0} ms" -f $sw.ElapsedMilliseconds)
    Write-Host '--- JSON hashed for turtlesim_msgs/msg/Pose'
    Write-Host ($xl.Run('TypeJson', 'turtlesim_msgs/msg/Pose'))
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
