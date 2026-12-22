# Automated checks for a built BeIndian workbook. Uses synthetic data only.
# Opens a throwaway copy of the .xlsm, imports modT_Harness.bas, drives forms and formulas
# through Excel COM, and prints PASS/FAIL per check. Exit code 0 = all passed.
# Needs: Excel for Windows, "Trust access to the VBA project object model" enabled.
# Not covered (manual): RefEdit drag-select, help panel updating on focus, ribbon appearance.
param(
    [Parameter(Mandatory)] [string]$BuiltXlsm,
    [Parameter(Mandatory)] [string]$WorkDir,
    [string]$ExpectedVersion
)
$ErrorActionPreference = 'Stop'
$harness = Join-Path $PSScriptRoot 'modT_Harness.bas'
New-Item -ItemType Directory -Force $WorkDir | Out-Null
$testBook = Join-Path $WorkDir 'beindian_test_copy.xlsm'
Copy-Item $BuiltXlsm $testBook -Force

$script:pass = 0; $script:fail = 0
function Check([string]$name, $actual, $expected) {
    if ("$actual" -eq "$expected") { $script:pass++; "PASS $name" }
    else { $script:fail++; "FAIL $name`n     expected: $expected`n     actual:   $actual" }
}
function Vals($rng) { ($rng.Value2 | ForEach-Object { if ($null -eq $_) { '' } else { $_ } }) -join ',' }
function Put($ws, [string]$topLeft, $rows) {
    $start = $ws.Range($topLeft)
    for ($r = 0; $r -lt $rows.Count; $r++) { for ($c = 0; $c -lt $rows[$r].Count; $c++) { $start.Offset($r, $c).Formula = [string]$rows[$r][$c] } }
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($testBook)
    $wb.VBProject.VBComponents.Import($harness) | Out-Null
    $mac = "'$($wb.Name)'!"; $b = "'" + $wb.Name + "'!"

    $data = $xl.Workbooks.Add()
    $main = $data.Worksheets.Item(1); $main.Name = 'Main'
    $src = $data.Worksheets.Add([Type]::Missing, $main); $src.Name = 'Data Src'
    $t = $data.Worksheets.Add([Type]::Missing, $src); $t.Name = 'T'
    $main.Activate()

    # ---------- Forms: structure ----------
    $r = $xl.Run("${mac}T_CheckAllForms")
    Check 'All forms: RefEdit fields, no legacy pickers, no overflow' ($r -replace '^.*issues=', '') '[]'
    $r = $xl.Run("${mac}T_HelpCheck")
    Check 'All generated forms: help panel with example' ($r -replace '^.*issues=', '') '[]'
    if ($ExpectedVersion) {
        $v = $xl.Run("${mac}BI_About")
        Check 'About version' $v[2, 2] "$ExpectedVersion (Excel Add-in)"
    }

    # ---------- Forms driven end to end (synthetic data) ----------
    Put $main 'A1' @(@('ABCPE1234F'), @('ABCPE1234'), @('AAAAA9999A'), @('12345ABCDE'))
    Put $src 'A1' @(@('ABCPE1234F'), @('ABCPE1234'), @('AAAAA9999A'), @('12345ABCDE'))
    Put $main 'B1' @(@('10'), @('20'), @('10'), @('30'), @('20'), @('40'))
    Put $main 'G1' @(@('Party', 'Amount'), @('P1', '500'), @('P2', '1500'), @('P3', '250'), @('P4', '900'), @('P5', '3000'))
    $benford = 123, 1890, 2345, 31, 456, 1102, 178, 9876, 15, 1999, 260, 1450, 3333, 112, 870, 1234, 145, 19, 2210, 670
    for ($i = 0; $i -lt $benford.Count; $i++) { $main.Range("Z$($i + 1)").Formula = [string]$benford[$i] }

    $main.Range('A1:A4').Select() | Out-Null
    Check 'Prefill: RefEdit with ATP-style address' ($xl.Run("${mac}T_Prefill", 'frmBI_F060')) 'RefEdit|$A$1:$A$4|$B$1'
    $xl.Run("${mac}T_RunForm", 'frmBI_F060', '$A$1:$A$4', '$C$1') | Out-Null
    Check 'PAN validator, same sheet' (Vals $main.Range('C1:C4')) 'True,False,True,False'
    $xl.Run("${mac}T_RunForm", 'frmBI_F060', "'Data Src'!`$A`$1:`$A`$4", '$D$1') | Out-Null
    Check 'PAN validator, other sheet' (Vals $main.Range('D1:D4')) 'True,False,True,False'
    $xl.Run("${mac}T_RunForm", 'frmBI_F045', '$B$1:$B$6', '$E$1') | Out-Null
    Check 'FindDuplicates' (Vals $main.Range('E1:E4')) '10,20,,'
    $xl.Run("${mac}T_RunForm", 'frmBI_F093', '$G$2:$H$6~2~2', '$J$1') | Out-Null
    Check 'TopN form, no header' (Vals $main.Range('J1:K2')) 'P5,3000,P2,1500'
    $xl.Run("${mac}T_RunForm", 'frmBI_F093', '$G$1:$H$6~2~2~TRUE', '$J$10') | Out-Null
    Check 'TopN form, HasHeader' (Vals $main.Range('J10:K12')) 'Party,Amount,P5,3000,P2,1500'
    $xl.Run("${mac}T_RunNamed", 'frmBI_Benford', 'txtRange=$Z$1:$Z$20~txtOutput=$M$1') | Out-Null
    Check 'Benford form output header' (Vals $main.Range('M1:P2')) 'Benford Law First Digit,,,,Digit,Frequency,Actual,Expected'
    Check 'Benford chart created' $main.ChartObjects().Count 1
    Put $main 'Q1' @(,@('kitten', 'sitting'))   # leading comma: keep a one-row table 2-D
    $xl.Run("${mac}T_RunForm", 'frmBI_F050', '$Q$1~$R$1', '$S$1') | Out-Null
    Check 'Fuzzy form (2 arguments)' $main.Range('S1').Text '3'

    # ---------- TopN family formulas ----------
    $main.Range('AB1').Formula2 = "=${b}BI_BottomN(G1:H6,2,2,TRUE)"
    $main.Range('AB20').Formula2 = "=${b}BI_TopPercent(G1:H6,2,0.7,TRUE)"
    $main.Range('AB30').Formula2 = "=${b}BI_BottomPercent(G2:H6,2,0.2)"
    $main.Range('AB40').Formula2 = "=${b}BI_TopN(G1:H1,2,2,TRUE)"
    $xl.Calculate()
    Check 'BottomN HasHeader' (Vals $main.Range('AB1:AC3')) 'Party,Amount,P3,250,P1,500'
    Check 'TopPercent 70% HasHeader' (Vals $main.Range('AB20:AC23')) 'Party,Amount,P5,3000,P2,1500,,'
    Check 'BottomPercent 20%' (Vals $main.Range('AB30:AC32')) 'P3,250,P1,500,P4,900'
    Check 'TopN header only -> #VALUE!' $main.Range('AB40').Text '#VALUE!'

    # ---------- TopN by category ----------
    $t.Activate()
    Put $t 'A1' @(@('Cat','Party','Amount'), @('A','p1','100'), @('B','p2','500'), @('A','p3','300'), @('A','p4','300'), @('B','p5','50'), @('A','p6','200'), @('C','p7','10'))
    $t.Range('E1').Formula2 = "=${b}BI_TopNByCategory(A1:C8,3,1,2,TRUE)"
    $t.Range('I1').Formula2 = "=${b}BI_TopNByCategory(A2:C8,3,1,1)"
    $xl.Calculate()
    Check 'TopNByCategory N=2 HasHeader' (Vals $t.Range('E1:G6')) 'Cat,Party,Amount,A,p3,300,A,p4,300,B,p2,500,B,p5,50,C,p7,10'
    Check 'TopNByCategory N=1 keeps ties' (Vals $t.Range('I1:K4')) 'A,p3,300,A,p4,300,B,p2,500,C,p7,10'

    # ---------- Product method interest (hand-calculated) ----------
    # Products 10000x10 + 15000x10 + 0 (negative ignored) + 5000x5 = 275000; x 4% / 365 = 30.14
    Put $t 'A20' @(@('=DATE(2025,4,1)','10000'), @('=DATE(2025,4,11)','15000'), @('=DATE(2025,4,21)','-2000'), @('=DATE(2025,4,26)','5000'))
    $t.Range('A25').Formula = '=DATE(2025,4,30)'
    $t.Range('D20').Formula2 = "=${b}BI_ProductInterest(A20:A23,B20:B23,A25,0.04)"
    $t.Range('J20').Formula2 = "=${b}BI_ProductInterest(A20:A23,B20:B23,A25,0.04,,FALSE)"
    $t.Range('O20').Formula2 = "=${b}BI_ProductInterest(A20:A23,B20:B23,DATE(2025,4,20),0.04)"
    $xl.Calculate()
    Check 'ProductInterest days' (Vals $t.Range('F21:F24')) '10,10,5,5'
    Check 'ProductInterest products' (Vals $t.Range('G21:G24')) '100000,150000,0,25000'
    Check 'ProductInterest total products' $t.Range('G25').Value2 '275000'
    Check 'ProductInterest interest, negatives ignored' $t.Range('G27').Value2 '30.14'
    Check 'ProductInterest interest, net (265000)' $t.Range('M27').Value2 '29.04'
    Check 'ProductInterest PeriodEnd before last date' $t.Range('O20').Value2 'Error: PeriodEnd is before the last balance date.'

    # ---------- Debtors FIFO (rows deliberately out of date order) ----------
    Put $t 'A40' @(
        @('=DATE(2025,4,5)','INV2','5000',''),
        @('=DATE(2025,4,1)','INV1','10000',''),
        @('=DATE(2025,4,10)','RCPT1','','12000'),
        @('=DATE(2025,4,25)','INV4','4000',''),
        @('=DATE(2025,4,15)','RCPT2','','5000'),
        @('=DATE(2025,4,20)','INV3','1500',''))
    $t.Range('F40').Formula2 = "=${b}BI_DebtorsFIFO(A40:A45,B40:B45,C40:C45,D40:D45,DATE(2025,4,30))"
    $t.Range('F60').Formula2 = "=${b}BI_DebtorsFIFO(A40:A45,B40:B45,C40:C45,D40:D45,DATE(2025,4,30),TRUE)"
    $t.Range('F70').Formula2 = "=${b}BI_DebtorsFIFO(A40:A41,B40:B41,C40:C41,{20000;0})"
    $xl.Calculate()
    $apr1 = 45748   # serial of 01-04-2025
    Check 'FIFO bill order' (Vals $t.Range('G41:G44')) 'INV1,INV2,INV3,INV4'
    Check 'FIFO settled' (Vals $t.Range('I41:I44')) '10000,5000,1500,500'
    Check 'FIFO balance' (Vals $t.Range('J41:J44')) '0,0,0,3500'
    Check 'FIFO status' (Vals $t.Range('K41:K44')) 'Settled,Settled,Settled,Part settled'
    Check 'FIFO last receipt (days after 1 Apr)' ((41..44 | ForEach-Object { $t.Range("L$_").Value2 - $apr1 }) -join ',') '9,14,19,24'
    Check 'FIFO days' (Vals $t.Range('M41:M44')) '9,10,0,5'
    Check 'FIFO totals (outstanding, advance, net)' (Vals $t.Range('J45:J47')) '3500,0,3500'
    Check 'FIFO only unsettled' ((Vals $t.Range('G61')) + '|' + (Vals $t.Range('F62'))) 'INV4|Total outstanding'
    Check 'FIFO excess receipt -> bills settled' (Vals $t.Range('J71:J72')) '0,0'
    Check 'FIFO excess receipt -> unadjusted advance' $t.Range('J74').Value2 '5000'

    # ---------- Relative Size Factor ----------
    Put $t 'A80' @(@('X','100'), @('X','40'), @('X','10'), @('Y','50'), @('Z','30'), @('Z','0'))
    $t.Range('D80').Formula2 = "=${b}BI_RelativeSizeFactor(A80:A85,B80:B85,1,0)"
    $t.Range('I80').Formula2 = "=${b}BI_RelativeSizeFactor(A80:A85,B80:B85,1,2)"
    $xl.Calculate()
    Check 'RSF Second=0 header' $t.Range('F80').Value2 'Last Value'
    Check 'RSF first to last' (Vals $t.Range('D81:G81')) 'X,100,10,10'
    Check 'RSF 1st/2nd with a single-item category' (Vals $t.Range('I81:L81')) 'X,100,40,2.5'

    # ---------- New forms end to end ----------
    $xl.Run("${mac}T_RunForm", 'frmBI_F103', '$A$20:$A$23~$B$20:$B$23~30-04-2025~0.04', '$R$1') | Out-Null
    Check 'ProductInterest form' $t.Range('U8').Value2 '30.14'
    $xl.Run("${mac}T_RunForm", 'frmBI_F104', '$A$40:$A$45~$B$40:$B$45~$C$40:$C$45~$D$40:$D$45~30-04-2025~TRUE', '$R$20') | Out-Null
    Check 'DebtorsFIFO form, only unsettled' (Vals $t.Range('S21:W21')) 'INV4,4000,500,3500,Part settled'
    $xl.Run("${mac}T_RunForm", 'frmBI_F102', '$A$1:$C$8~3~1~1~TRUE', '$R$40') | Out-Null
    Check 'TopNByCategory form' (Vals $t.Range('R40:T41')) 'Cat,Party,Amount,A,p3,300'

    $data.Close($false)
    $wb.Close($false)
} finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
"RESULT pass=$($script:pass) fail=$($script:fail)"
if ($script:fail -gt 0) { exit 1 }
