# Lab Tools installer: sets up the Excel "Extract Data" button on this computer. No Python or admin rights needed.
# Run install_labtools.bat (it starts this script). Safe to run again to update.
#   - copies the portable Python (installer\support\runtime\python) to %LOCALAPPDATA%\LabTools\python
#   - copies PythonScript\dist\LabTools.xlam to Excel's add-ins folder and turns it on
#   - writes config.json so the button uses that Python and the scripts in the PythonScript folder
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot                                     # ...\PythonScript\installer\support
# ...\PythonScript, two levels up (GetDirectoryName is brackets-safe, unlike Split-Path)
$scripts = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetDirectoryName($here))
$failed = $false

function Ok($msg)   { Write-Host "[OK]   $msg" -ForegroundColor Green }
function Info($msg) { Write-Host "       $msg" }
function Fail($msg) { Write-Host "[FAIL] $msg" -ForegroundColor Red; $script:failed = $true }

$runtimeSrc = Join-Path $here 'runtime\python'
$xlamSrc    = Join-Path $scripts 'dist\LabTools.xlam'
$script     = Join-Path $scripts 'run_from_excel.py'
$runtimeDst = Join-Path $env:LOCALAPPDATA 'LabTools\python'
$addinsDir  = Join-Path $env:APPDATA 'Microsoft\AddIns'
$xlamDst    = Join-Path $addinsDir 'LabTools.xlam'
$configDst  = Join-Path $addinsDir 'config.json'
$python     = Join-Path $runtimeDst 'python.exe'

Write-Host ""
Write-Host "Lab Tools installer"
Write-Host "Scripts folder: $scripts"
Write-Host ""

# ---- 1. checks -------------------------------------------------------------------------------------------------
if (-not (Test-Path -LiteralPath 'Registry::HKEY_CLASSES_ROOT\Excel.Application')) { Fail "Microsoft Excel (desktop) is not installed on this computer." }
foreach ($item in @($runtimeSrc, $xlamSrc, $script)) {
    if (-not (Test-Path -LiteralPath $item)) { Fail "Missing next to the installer: $item" }
}
if (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) {
    Fail "Excel is open. Save your work, close every Excel window, then run the installer again."
}
if ($failed) { exit 1 }
Ok "Checks passed (Excel installed and closed, installer files present)."

# ---- 2. portable Python --------------------------------------------------------------------------------------
try {
    $srcVersion = Get-Content -LiteralPath (Join-Path $runtimeSrc 'runtime_version.txt') -Raw
    $dstVersionFile = Join-Path $runtimeDst 'runtime_version.txt'
    $dstVersion = if (Test-Path -LiteralPath $dstVersionFile) { Get-Content -LiteralPath $dstVersionFile -Raw } else { '' }
    if ($srcVersion -eq $dstVersion -and (Test-Path -LiteralPath $python)) {
        Ok "Portable Python already up to date in $runtimeDst"
    } else {
        Info "Copying portable Python (about 50 MB)..."
        $null = & robocopy $runtimeSrc $runtimeDst /MIR /R:1 /W:1 /NFL /NDL /NJH /NJS /NP
        if ($LASTEXITCODE -ge 8) { throw "robocopy failed with exit code $LASTEXITCODE" }
        Ok "Portable Python copied to $runtimeDst"
    }
} catch { Fail "Could not copy the portable Python: $($_.Exception.Message)"; exit 1 }

# ---- 3. add-in and config ------------------------------------------------------------------------------------
try {
    New-Item -ItemType Directory -Force -Path $addinsDir | Out-Null
    Copy-Item -LiteralPath $xlamSrc -Destination $xlamDst -Force
    # Written by hand: the add-in's reader only understands \\ escapes.
    $json = '{"python_path": "' + ($python -replace '\\', '\\') + '", "script_folder": "' + ($scripts -replace '\\', '\\') + '"}'
    [System.IO.File]::WriteAllText($configDst, $json + "`r`n", (New-Object System.Text.UTF8Encoding $false))
    Ok "Add-in and config.json copied to $addinsDir"
    # A folder that came as a download or ZIP marks its files as "from the Internet" (Zone.Identifier), and Excel then
    # refuses to turn the add-in on ("Unable to set the Installed property of the AddIn class"). Only the installed
    # copy is unblocked; Office's security settings are not touched.
    Unblock-File -LiteralPath $xlamDst -ErrorAction Stop
    Ok "LabTools.xlam unblocked for Excel on this computer."
} catch { Fail "Could not copy the add-in: $($_.Exception.Message)"; exit 1 }

# ---- 4. turn the add-in on in Excel --------------------------------------------------------------------------
$before = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    $addin = $excel.AddIns.Add($xlamDst, $false)
    $addin.Installed = $true
    $book.Close($false)
    Ok "Lab Tools add-in turned on in Excel."
} catch {
    Fail "Could not turn the add-in on automatically: $($_.Exception.Message)"
    Info "Do it by hand: Excel > File > Options > Add-ins > Manage: Excel Add-ins > Go > tick LabTools."
} finally {
    if ($excel) {
        $excel.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Start-Sleep -Seconds 2
    Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | Stop-Process -Force
}

# ---- 5. test the installed setup -----------------------------------------------------------------------------
$null = & $python -c "import xlwings, win32com.client, openpyxl" 2>&1
if ($LASTEXITCODE -eq 0) { Ok "Portable Python loads xlwings, pywin32 and openpyxl." } else { Fail "Portable Python could not load its packages." }
$null = & $python $script --help 2>&1
if ($LASTEXITCODE -eq 0) { Ok "The Lab Tools scripts in $scripts run." } else { Fail "Could not run $script with the portable Python." }

Write-Host ""
if ($failed) {
    Write-Host "Installation finished with problems (see [FAIL] lines above)." -ForegroundColor Red
    exit 1
}
Write-Host "Done. Start Excel and look for the Lab Tools tab on the ribbon." -ForegroundColor Green
Write-Host "If it's missing: File > Options > Add-ins > Manage: Excel Add-ins > Go > tick LabTools."
exit 0
