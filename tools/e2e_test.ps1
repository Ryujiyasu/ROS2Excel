# End-to-end check: a sender process + ROS2Excel.xlsm (ListenFor) -> dump sheets.
# ASCII-only on purpose (PowerShell 5.1 + BOM-less file).
param(
    [double]$Seconds = 10,
    [string]$Python = 'python',                      # e.g. a venv python that has cyclonedds
    [string]$Sender = 'fake_spdp.py',                # or real_cyclone.py / cyclone_probe.py
    [double]$SenderSeconds = 6,
    [string]$SenderArgs = '',                        # extra args, e.g. '--pattern square'
    [string]$Snapshot = '',                          # PNG path: export the grid sheet as an image
    [double]$DropPct = 0                             # Lv4: drop this % of new pose sends (tests resend)
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$xlsm = Join-Path $root 'ROS2Excel.xlsm'

function Show-Rows($ws, $from, $to, $cols) {
    for ($r = $from; $r -le $to; $r++) {
        $cells = @(); for ($c = 1; $c -le $cols; $c++) { $cells += $ws.Cells.Item($r, $c).Text }
        if (($cells -join '').Length -gt 0) { Write-Host ($cells -join ' | ') }
    }
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Open($xlsm)
    [void]$xl.Run('ClearAll')
    [void]$xl.Run('SetConfig', 'B12', $DropPct)
    if ($Sender -like '*.sh') {
        # real ROS 2 inside WSL: translate C:\... to /mnt/c/...
        $p = "$PSScriptRoot\$Sender" -replace '\\', '/'
        $p = '/mnt/' + $p.Substring(0, 1).ToLower() + $p.Substring(2)
        $py = Start-Process 'wsl.exe' -ArgumentList (@('-d', 'Ubuntu', '--', 'bash', "`"$p`"", "$SenderSeconds") + ($SenderArgs -split ' ' | Where-Object { $_ })) -PassThru -NoNewWindow
    } else {
        $py = Start-Process $Python -ArgumentList (@("`"$PSScriptRoot\$Sender`"", '--seconds', "$SenderSeconds") + ($SenderArgs -split ' ' | Where-Object { $_ })) -PassThru -NoNewWindow
    }
    $n = $xl.Run('ListenForReport', $Seconds)
    $py.WaitForExit()
    Write-Host "packets received: $n"
    Write-Host ("turtle: " + $xl.Run('PoseText'))
    if ($Snapshot) {
        $wg = $wb.Worksheets.Item(1)
        $wg.Activate()
        $rng = $wg.Range('A1:AW48')
        $rng.CopyPicture(1, -4147)                  # xlScreen, xlPicture
        $co = $wg.ChartObjects().Add(0, 0, $rng.Width, $rng.Height)
        $co.Activate()
        $co.Chart.Paste()
        [void]$co.Chart.Export($Snapshot)
        $co.Delete()
        Write-Host "snapshot: $Snapshot"
    }

    # sheet order: 1 grid, 2 participants, 3 endpoints, 4 log, 5 config
    Write-Host '=== participants ==='
    Show-Rows $wb.Worksheets.Item(2) 4 12 17
    Write-Host '=== endpoints ==='
    Show-Rows $wb.Worksheets.Item(3) 1 15 12
    Write-Host '=== log (first 12) ==='
    $wl = $wb.Worksheets.Item(4)
    Show-Rows $wl 1 12 6
    Write-Host '=== log summary (submessage pattern -> packets) ==='
    $last = $wl.Cells.Item($wl.Rows.Count, 1).End(-4162).Row
    $vals = $wl.Range("F2:F$last").Value2
    $tally = @{}
    foreach ($v in $vals) {
        $k = ([string]$v) -replace '\d+', '#'
        if ($tally.ContainsKey($k)) { $tally[$k]++ } else { $tally[$k] = 1 }
    }
    $tally.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { Write-Host ("{0,5}  {1}" -f $_.Value, $_.Key) }
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
