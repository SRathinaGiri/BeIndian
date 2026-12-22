# Applies the repo's VBA sources to a base BeIndian workbook and saves .xlsm + .xlam.
# Called by tools\build_release.ps1; not normally run directly.
#
# - Forms/modules that exist only in the repo are imported (forms bring their .frx layout).
# - Every existing form and module gets its code replaced from the repo (src\forms, src\vba).
# - Range fields are RefEdit controls; legacy TextBox + "..." pickers in an older base are converted.
# - A generated form whose PARAM_COUNT grew gets the missing lblArgN / txtArgN controls.
# - Form layouts of forms already in the base come from the base workbook, not the repo .frx.
# - The ribbon (customUI) is not touched here; tools\lib\patch_customui.py does that afterwards.
param(
    [Parameter(Mandatory)] [string]$BaseXlsm,
    [Parameter(Mandatory)] [string]$RepoRoot,
    [Parameter(Mandatory)] [string]$OutXlsm,
    [Parameter(Mandatory)] [string]$OutXlam,
    [Parameter(Mandatory)] [string]$ExportDir,
    [string[]]$SkipModules = @()
)
$ErrorActionPreference = 'Stop'

$RefEditGuid = '{00024517-0000-0000-C000-000000000046}'

# Hand-built forms: range TextBox -> its legacy picker button (only present in v1.0.0-era bases).
$dedicated = @{
    'frmBI_Benford'          = @{ txtRange = 'cmdPickRange'; txtOutput = 'cmdPickOutput' }
    'frmBI_DateTool'         = @{ txtHolidays = 'cmdPickHolidays'; txtOutput = 'cmdPickOutput' }
    'frmBI_EMISchedule'      = @{ txtOutput = 'cmdPickOutput' }
    'frmBI_FinancialTool'    = @{ txtCashFlows = 'cmdPickCashFlows'; txtOutput = 'cmdPickOutput' }
    # txtArgs keeps its append button (cmdPickRange): a RefEdit can't hold a multi-line argument list.
    'frmBI_FunctionLauncher' = @{ txtOutput = 'cmdPickOutput' }
    'frmBI_Score'            = @{ txtData = 'cmdPickData'; txtCurrent = 'cmdPickCurrent'; txtOutput = 'cmdPickOutput' }
    'frmBI_StatsTool'        = @{ txtCashFlows = 'cmdPickCashFlows'; txtOutput = 'cmdPickOutput' }
    'frmBI_TextTool'         = @{ txtOutput = 'cmdPickOutput' }
}

function Get-RepoFormPath([string]$name) {
    foreach ($dir in @('src\forms', 'src\forms\generated')) {
        $p = Join-Path $RepoRoot "$dir\$name.frm"
        if (Test-Path $p) { return $p }
    }
    throw "No repo source for form $name"
}

# Code after the VERSION/Begin/Attribute header of an exported .frm/.bas (cp1252, as the VBE writes it).
function Get-CodeBody([string]$path) {
    $lines = Get-Content -LiteralPath $path -Encoding ([System.Text.Encoding]::GetEncoding(1252))
    $last = -1
    for ($i = 0; $i -lt $lines.Count; $i++) { if ($lines[$i] -like 'Attribute VB_*') { $last = $i } }
    return ($lines[($last + 1)..($lines.Count - 1)] -join "`r`n")
}

function Set-Code($component, [string]$path) {
    $cm = $component.CodeModule
    if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
    $cm.AddFromString((Get-CodeBody $path))
}

function Find-Control($designer, [string]$name) {
    foreach ($c in $designer.Controls) { if ($c.Name -eq $name) { return $c } }
    return $null
}

function Set-Geom($ctl, [double]$left, [double]$top, [double]$width, [double]$height) {
    # MSForms extender properties are Single on some controls and Double on others when set via COM.
    foreach ($pair in @(@('Left', $left), @('Top', $top), @('Width', $width), @('Height', $height))) {
        try { $ctl.($pair[0]) = [single]$pair[1] } catch { $ctl.($pair[0]) = [double]$pair[1] }
    }
}

function Convert-ToRefEdit($designer, [string]$textName, [string]$buttonName) {
    $tb = Find-Control $designer $textName
    if ($null -eq $tb) { return $false }
    $btn = if ($buttonName) { Find-Control $designer $buttonName } else { $null }
    $left = $tb.Left; $top = $tb.Top; $height = $tb.Height; $width = $tb.Width
    $tab = $tb.TabIndex; $visible = $tb.Visible; $tip = $tb.ControlTipText; $text = $tb.Text
    if ($null -ne $btn) {
        # The RefEdit's own collapse button takes the place of the old "..." button.
        $width = ($btn.Left + $btn.Width) - $left
        $designer.Controls.Remove($buttonName)
    }
    $designer.Controls.Remove($textName)
    $re = $designer.Controls.Add('RefEdit.Ctrl', $textName, $true)
    Set-Geom $re $left $top $width $height
    $re.TabIndex = $tab; $re.Visible = $visible; $re.ControlTipText = $tip
    if ($text) { $re.Text = $text }
    return $true
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.EnableEvents = $false
$xl.AutomationSecurity = 3   # msoAutomationSecurityForceDisable: no Workbook_Open while building
try {
    $wb = $xl.Workbooks.Open($BaseXlsm)
    $proj = $wb.VBProject
    $existing = @{}; foreach ($c in $proj.VBComponents) { $existing[$c.Name] = $true }

    foreach ($f in @(Get-ChildItem (Join-Path $RepoRoot 'src\forms\*.frm')) + @(Get-ChildItem (Join-Path $RepoRoot 'src\forms\generated\*.frm'))) {
        if (-not $existing.ContainsKey($f.BaseName)) { $proj.VBComponents.Import($f.FullName) | Out-Null; "Imported form $($f.BaseName)" }
    }

    $converted = 0
    foreach ($c in @($proj.VBComponents)) {
        if ($c.Type -ne 3) { continue }
        $d = $c.Designer
        if ($dedicated.ContainsKey($c.Name)) {
            foreach ($kv in $dedicated[$c.Name].GetEnumerator()) {
                if (-not (Convert-ToRefEdit $d $kv.Key $kv.Value)) { throw "$($c.Name): $($kv.Key) not found" }
                $converted++
            }
        } elseif ($c.Name -like 'frmBI_F*') {
            for ($i = 1; $i -le 12; $i++) {
                if (Convert-ToRefEdit $d "txtArg$i" "cmdArg$i") { $converted++ }
            }
            if (-not (Convert-ToRefEdit $d 'txtOutput' 'cmdOutput')) { throw "$($c.Name): txtOutput not found" }
            $converted++
            $body = Get-CodeBody (Get-RepoFormPath $c.Name)
            $paramCount = [int]([regex]::Match($body, 'PARAM_COUNT As Long = (\d+)').Groups[1].Value)
            for ($i = 2; $i -le $paramCount; $i++) {
                if ($null -ne (Find-Control $d "txtArg$i")) { continue }
                $prevTxt = Find-Control $d "txtArg$($i - 1)"; $prevLbl = Find-Control $d "lblArg$($i - 1)"
                $lbl = $d.Controls.Add('Forms.Label.1', "lblArg$i", $true)
                Set-Geom $lbl $prevLbl.Left ($prevLbl.Top + 24) $prevLbl.Width $prevLbl.Height
                $re = $d.Controls.Add('RefEdit.Ctrl', "txtArg$i", $true)
                Set-Geom $re $prevTxt.Left ($prevTxt.Top + 24) $prevTxt.Width $prevTxt.Height
                try { $re.TabIndex = [int16]($prevTxt.TabIndex + 1) } catch { $re.TabIndex = [int]($prevTxt.TabIndex + 1) }
                "  $($c.Name): added lblArg$i/txtArg$i"
            }
        } elseif ($c.Name -ne 'frmBI_About') {
            throw "Form $($c.Name) is not known to the builder; add it to `$dedicated or name it frmBI_Fnnn."
        }
        Set-Code $c (Get-RepoFormPath $c.Name)
    }
    "RefEdit fields set: $converted"

    foreach ($f in Get-ChildItem (Join-Path $RepoRoot 'src\vba\*.bas')) {
        if ($SkipModules -contains $f.BaseName) { "Skipped module $($f.BaseName) (kept from base workbook)"; continue }
        if ($existing.ContainsKey($f.BaseName)) {
            Set-Code $proj.VBComponents.Item($f.BaseName) $f.FullName
        } else {
            $proj.VBComponents.Import($f.FullName) | Out-Null; "Imported module $($f.BaseName)"
        }
    }
    'Module code replaced from repo'

    $hasRefEdit = $false
    foreach ($r in $proj.References) { if ($r.Guid -eq $RefEditGuid) { $hasRefEdit = $true } }
    if (-not $hasRefEdit) { $proj.References.AddFromGuid($RefEditGuid, 1, 0) | Out-Null; 'Added RefEdit reference' }

    New-Item -ItemType Directory -Force $ExportDir | Out-Null
    foreach ($c in $proj.VBComponents) {
        if ($c.Type -eq 3) { $c.Export((Join-Path $ExportDir "$($c.Name).frm")) }
    }

    $wb.SaveAs($OutXlsm, 52)   # xlOpenXMLWorkbookMacroEnabled
    $wb.SaveAs($OutXlam, 55)   # xlOpenXMLAddIn
    $wb.Close($false)
    'Saved workbook and add-in'
} finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    [GC]::Collect()
}
