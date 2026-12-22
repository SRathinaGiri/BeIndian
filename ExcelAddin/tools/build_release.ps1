<#
.SYNOPSIS
  Builds the BeIndian .xlsm and .xlam from the repo sources and tests them.

.DESCRIPTION
  1. Reads the version from manifest\version.json and checks modBI_Core's BI_VERSION matches.
  2. Refuses to build while src\vba or src\forms has uncommitted changes (unless -AllowDirty),
     so unreleased work can't slip into a release. Modules in -SkipModules are kept as they are
     in the base workbook and are not checked.
  3. Applies src\forms and src\vba to the base workbook (tools\lib\Build-Workbook.ps1).
  4. Writes src\customUI (ribbon XML + icons) into both packages (tools\lib\patch_customui.py).
  5. Runs tools\tests\run_tests.ps1 on the result (unless -SkipTests).
  6. Only if everything passes, copies the .xlsm and .xlam to dist\ with the version in the name.

  The help workbook (dist\BeIndian_Excel_Addin_Help_v*.xlsx) is maintained by hand.
  Requires Excel for Windows with "Trust access to the VBA project object model" enabled, and Python 3.

.EXAMPLE
  pwsh tools\build_release.ps1
.EXAMPLE
  pwsh tools\build_release.ps1 -SkipModules modBI_Forensics   # keep Forensics as in the base workbook
#>
param(
    # Workbook the build starts from. Default: the highest-versioned dist\BeIndian_Excel_Addin_Source_v*.xlsm.
    [string]$BaseXlsm,
    # Standard modules to leave as they are in the base workbook (e.g. ones with unfinished edits).
    [string[]]$SkipModules = @(),
    # Build even if src\ has uncommitted changes (for trying things out; not for a release).
    [switch]$AllowDirty,
    [switch]$SkipTests,
    # Copy the exported .frx form layouts back into src\forms (needed after the builder adds controls).
    [switch]$SyncFrx
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent

function Fail([string]$message) { Write-Host "BUILD STOPPED: $message" -ForegroundColor Red; exit 1 }

# --- 1. Version ---
$manifest = Get-Content (Join-Path $repo 'manifest\version.json') -Raw | ConvertFrom-Json
$version = $manifest.version
$core = Get-Content (Join-Path $repo 'src\vba\modBI_Core.bas') -Raw
$coreVersion = [regex]::Match($core, 'BI_VERSION As String = "([^"]+)"').Groups[1].Value
if ($coreVersion -ne "$version (Excel Add-in)") {
    Fail "manifest\version.json says $version but modBI_Core BI_VERSION is '$coreVersion'. Update both (and the Build Date in BI_About)."
}
"Building BeIndian $version"

# --- 2. Uncommitted changes ---
$dirty = @(git -C $repo status --porcelain -- src | ForEach-Object { $_.Substring(3) } |
    Where-Object { $name = [IO.Path]::GetFileNameWithoutExtension($_); -not ($SkipModules -contains $name) })
if ($dirty.Count -gt 0 -and -not $AllowDirty) {
    Fail ("uncommitted changes in:`n  " + ($dirty -join "`n  ") + "`nCommit them, list unfinished modules in -SkipModules, or pass -AllowDirty for a trial build.")
}

# --- 3. Build ---
if (-not $BaseXlsm) {
    $BaseXlsm = Get-ChildItem (Join-Path $repo 'dist\BeIndian_Excel_Addin_Source_v*.xlsm') |
        Sort-Object { [version]([regex]::Match($_.Name, 'v(\d+\.\d+\.\d+)').Groups[1].Value) } |
        Select-Object -Last 1 -ExpandProperty FullName
    if (-not $BaseXlsm) { Fail 'no base workbook found in dist\; pass -BaseXlsm.' }
}
"Base workbook: $BaseXlsm"
$work = Join-Path ([IO.Path]::GetTempPath()) ("BeIndianBuild_" + (Get-Date -Format 'yyyyMMdd_HHmmss'))
New-Item -ItemType Directory -Force $work | Out-Null
$base = Join-Path $work 'base.xlsm'
Copy-Item $BaseXlsm $base
$outXlsm = Join-Path $work "BeIndian_Excel_Addin_Source_v$version.xlsm"
$outXlam = Join-Path $work "BeIndian_Excel_Addin_v$version.xlam"
$exportDir = Join-Path $work 'export'

$excelBefore = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
function Stop-BuildExcel {
    # Only instances started by this build; the user's own Excel windows are left alone.
    Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $excelBefore -notcontains $_.Id } | Stop-Process -Force
}
try {
    & (Join-Path $PSScriptRoot 'lib\Build-Workbook.ps1') -BaseXlsm $base -RepoRoot $repo -OutXlsm $outXlsm -OutXlam $outXlam -ExportDir $exportDir -SkipModules $SkipModules
} catch {
    Stop-BuildExcel
    Fail "workbook build failed: $_"
}
Stop-BuildExcel

# --- 4. Ribbon ---
python -I (Join-Path $PSScriptRoot 'lib\patch_customui.py') $repo $outXlsm $outXlam
if ($LASTEXITCODE -ne 0) { Fail 'ribbon patch failed.' }

# --- 5. Tests ---
if (-not $SkipTests) {
    $job = Start-Job -ScriptBlock {
        param($script, $xlsm, $dir, $ver)
        & $script -BuiltXlsm $xlsm -WorkDir $dir -ExpectedVersion $ver
    } -ArgumentList (Join-Path $PSScriptRoot 'tests\run_tests.ps1'), $outXlsm, (Join-Path $work 'tests'), $version
    if (-not (Wait-Job $job -Timeout 600)) { Stop-Job $job; Stop-BuildExcel; Fail 'tests timed out (an Excel dialog may have blocked automation).' }
    $out = @(Receive-Job $job 2>&1); Remove-Job $job -Force
    Stop-BuildExcel
    $out | ForEach-Object { if ($_ -like 'FAIL*') { Write-Host $_ -ForegroundColor Red } else { "$_" } }
    # The RESULT line is the test script's own verdict; a crash before it counts as failure.
    if (-not ($out | Where-Object { "$_" -match '^RESULT pass=\d+ fail=0$' })) { Fail "tests failed; nothing copied to dist\. Build files kept in $work" }
}

# --- 6. Publish to dist ---
Copy-Item $outXlsm, $outXlam (Join-Path $repo 'dist') -Force
"Copied to dist\: $(Split-Path $outXlsm -Leaf), $(Split-Path $outXlam -Leaf)"
if ($SyncFrx) {
    $n = 0
    foreach ($frx in Get-ChildItem (Join-Path $exportDir '*.frx')) {
        foreach ($dir in @('src\forms', 'src\forms\generated')) {
            $dst = Join-Path $repo "$dir\$($frx.Name)"
            if (Test-Path $dst) { Copy-Item $frx.FullName $dst -Force; $n++ }
        }
    }
    "Synced $n .frx layouts into src\forms"
}
"Done. Manual checks still needed: RefEdit drag-select, help panel on focus, new ribbon buttons."
