# Lab Tools uninstaller: removes the Excel button, its config and the local portable Python from this computer.
# Never touches the scripts folder or any spreadsheet. Use -Yes to skip the questions.
param([switch]$Yes)
$ErrorActionPreference = 'Stop'

function Ok($msg)   { Write-Host "[OK]   $msg" -ForegroundColor Green }
function Fail($msg) { Write-Host "[FAIL] $msg" -ForegroundColor Red }
function Confirm($question) {
    if ($Yes) { return $true }
    return (Read-Host "$question [y/N]") -match '^(y|yes)$'
}

$addinsDir  = Join-Path $env:APPDATA 'Microsoft\AddIns'
$xlam       = Join-Path $addinsDir 'LabTools.xlam'
$config     = Join-Path $addinsDir 'config.json'
$runtimeDir = Join-Path $env:LOCALAPPDATA 'LabTools'
$settings   = 'HKCU:\Software\VB and VBA Program Settings\LabTools'

if (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) {
    Fail "Excel is open. Close every Excel window, then run the uninstaller again."
    exit 1
}

$before = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    foreach ($addin in @($excel.AddIns)) {
        if ($addin.Name -eq 'LabTools.xlam' -and $addin.Installed) { $addin.Installed = $false }
    }
    $book.Close($false)
    Ok "Lab Tools add-in turned off in Excel."
} catch {
    Fail "Could not turn the add-in off in Excel: $($_.Exception.Message)"
} finally {
    if ($excel) {
        $excel.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Start-Sleep -Seconds 2
    Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | Stop-Process -Force
}

foreach ($file in @($xlam, $config)) {
    if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force; Ok "Removed $file" }
}
if ((Test-Path -LiteralPath $runtimeDir) -and (Confirm "Remove the portable Python in $runtimeDir?")) {
    Remove-Item -LiteralPath $runtimeDir -Recurse -Force
    Ok "Removed $runtimeDir"
}
if ((Test-Path -LiteralPath $settings) -and (Confirm "Forget the log folders remembered for each workbook?")) {
    Remove-Item -LiteralPath $settings -Recurse -Force
    Ok "Removed remembered log folders."
}
Write-Host ""
Write-Host "Lab Tools removed. The scripts folder and your spreadsheets were not touched."
exit 0
