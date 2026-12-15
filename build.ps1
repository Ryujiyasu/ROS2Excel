# Build ROS2Excel.xlsm from src/*.bas (UTF-8) via Excel COM.
# Requires: Excel > Trust Center > "Trust access to the VBA project object model".
# Note: keep this file ASCII-only (Windows PowerShell 5.1 reads BOM-less scripts as ANSI).
param([string]$Out = (Join-Path $PSScriptRoot 'ROS2Excel.xlsm'))
$ErrorActionPreference = 'Stop'

$src  = Join-Path $PSScriptRoot 'src'
$tmp  = Join-Path $env:TEMP 'ros2excel_build'
New-Item -ItemType Directory -Force $tmp | Out-Null
$sjis = [Text.Encoding]::GetEncoding(932)
$utf8 = New-Object Text.UTF8Encoding($false)

# The built file is published: blank Author / Last modified by, which Office fills in from the account.
# (Workbook.RemovePersonalInformation hangs the hidden Excel on SaveAs, so edit docProps/core.xml instead.)
function Clear-Author([string]$path) {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem   # ZipFile lives here
    $zip = [IO.Compression.ZipFile]::Open($path, 'Update')
    try {
        $e = $zip.GetEntry('docProps/core.xml')
        $r = New-Object IO.StreamReader($e.Open()); $xml = $r.ReadToEnd(); $r.Close()
        $xml = $xml -replace '<dc:creator>[^<]*</dc:creator>', '<dc:creator></dc:creator>' `
                    -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>'
        $e.Delete()
        $w = New-Object IO.StreamWriter($zip.CreateEntry('docProps/core.xml').Open(), $utf8); $w.Write($xml); $w.Close()
        # workbook.xml remembers the folder it was saved in (C:\Users\<name>\...)
        $e = $zip.GetEntry('xl/workbook.xml')
        $r = New-Object IO.StreamReader($e.Open()); $xml = $r.ReadToEnd(); $r.Close()
        $xml = $xml -replace '(<x15ac:absPath url=")[^"]*(")', '$1$2'
        $e.Delete()
        $w = New-Object IO.StreamWriter($zip.CreateEntry('xl/workbook.xml').Open(), $utf8); $w.Write($xml); $w.Close()
    } finally { $zip.Dispose() }
}

# VBE imports .bas as ANSI (cp932 on Japanese Windows): convert, and refuse lossy chars.
$modules = @()
foreach ($f in Get-ChildItem $src -Filter *.bas) {
    $text = [IO.File]::ReadAllText($f.FullName, $utf8) -replace "`r?`n", "`r`n"
    $bytes = $sjis.GetBytes($text)
    if ($sjis.GetString($bytes) -ne $text) { throw "$($f.Name): contains characters not representable in cp932" }
    $dst = Join-Path $tmp $f.Name
    [IO.File]::WriteAllBytes($dst, $bytes)
    $modules += $dst
}
$twText = [IO.File]::ReadAllText((Join-Path $src 'ThisWorkbook.cls'), $utf8)


$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    foreach ($m in $modules) { [void]$wb.VBProject.VBComponents.Import($m) }

    $cm = $wb.VBProject.VBComponents.Item('ThisWorkbook').CodeModule
    if ($cm.CountOfLines -gt 0 -and $cm.Lines(1, $cm.CountOfLines) -match 'Option Explicit') {
        $twText = $twText -replace '(?m)^Option Explicit\r?\n', ''
    }
    $cm.AddFromString($twText)

    [void]$xl.Run('SetupWorkbook')
    $wb.Worksheets.Item(1).Activate()
    # Save outside OneDrive first, then copy (SaveAs into a synced folder can fail).
    $staged = Join-Path $tmp 'ROS2Excel.xlsm'
    if (Test-Path $staged) { Remove-Item $staged -Force }
    $wb.SaveAs($staged, 52)   # xlOpenXMLWorkbookMacroEnabled
    $wb.Close($false)
    $wb = $null
    Clear-Author $staged
    Copy-Item $staged $Out -Force
    Write-Host "built: $Out"
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
