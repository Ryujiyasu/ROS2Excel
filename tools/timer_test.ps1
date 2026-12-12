# Checks the real button path: StartListen (SetTimer + AddressOf) while Excel idles, then StopListen.
# While the Windows timer callback is running, Excel rejects COM calls (RPC_E_CALL_REJECTED),
# so every call goes through Invoke-Xl, which retries. ASCII-only on purpose.
param([string]$Python = 'python', [string]$Sender = 'fake_spdp.py', [int]$WaitSeconds = 9,
      [double]$SenderSeconds = 6)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent

function Invoke-Xl([scriptblock]$Call) {
    for ($i = 0; $i -lt 200; $i++) {
        try { return (& $Call) }
        catch {
            if ("$_" -notmatch '0x80010001|0x8001010A') { throw }
            Start-Sleep -Milliseconds 25
        }
    }
    throw 'Excel kept rejecting the call'
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Open((Join-Path $root 'ROS2Excel.xlsm'))
    [void]$xl.Run('ClearAll')
    [void]$xl.Run('StartListen')
    Write-Host ("after start: " + (Invoke-Xl { $xl.Run('StatusText') }))
    $py = Start-Process $Python -ArgumentList @("`"$PSScriptRoot\$Sender`"", '--seconds', "$SenderSeconds") -PassThru -NoNewWindow
    Start-Sleep -Seconds $WaitSeconds          # Excel is idle here; only the Windows timer drives it
    Write-Host ("while running: " + (Invoke-Xl { $xl.Run('StatusText') }))
    Write-Host ("turtle: " + (Invoke-Xl { $xl.Run('PoseText') }))
    Write-Host ("stats: " + (Invoke-Xl { $xl.Run('NodeStats') }))
    [void](Invoke-Xl { $xl.Run('StopListen') })
    Write-Host ("after stop: " + (Invoke-Xl { $xl.Run('StatusText') }))
    $py.WaitForExit()
}
finally {
    if ($wb) { try { $wb.Close($false) } catch {} }
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
