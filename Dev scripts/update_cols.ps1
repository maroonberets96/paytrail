param([Parameter(Mandatory)][string]$pw, [string]$live = ".\PayTrail Register.xlsm")
$ErrorActionPreference = 'Stop'
$scratch = Split-Path -Parent $MyInvocation.MyCommand.Path
Copy-Item -LiteralPath $live -Destination (Join-Path $scratch ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }
function Fmt($ws, $from, $to) { $ws.Range($from).Copy() | Out-Null; $ws.Range($to).PasteSpecial(-4122) | Out-Null }
function W($ws, $col, $w) { $ws.Range("${col}1").EntireColumn.ColumnWidth = [double]$w }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($live)
    $xl.EnableEvents = $false
    $p1 = $wb.Worksheets.Item("Print Part 1"); $p1.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    if ($p1.Range("F24").MergeArea.Address(0, 0) -ne 'F24:G24') { throw "Total row not as expected" }
    $dLeft = $p1.Range("E1").Left; $iLeft = $p1.Range("I1").Left

    # Yes/No columns just wide enough; Amount narrower; the space goes to Address (G). Box edges stay put.
    $c = $p1.Range("C1").ColumnWidth; $g = $p1.Range("G1").ColumnWidth
    W $p1 'D' 7; W $p1 'C' ($c + ($dLeft - $p1.Range("E1").Left) / 5.6)
    W $p1 'F' 8; W $p1 'H' 11
    W $p1 'G' ($g + ($iLeft - $p1.Range("I1").Left) / 5.6)
    $p1.Range("AB1").EntireColumn.ColumnWidth = [double]($p1.Range("B1").ColumnWidth + $p1.Range("C1").ColumnWidth)

    # Amounts right-aligned at the end
    $p1.Range("H18:H23").HorizontalAlignment = -4152

    # Total spans G:H so the bigger figure fits; TOTAL label in F
    $tot = $p1.Range("H24").Formula
    $p1.Range("F24:G24").UnMerge()
    Fmt $p1 "H24" "G24"
    $xl.CutCopyMode = $false
    $p1.Range("H24").ClearContents()
    $p1.Range("G24").Formula = $tot
    $p1.Range("G24:H24").Merge()
    $p1.Range("G24:H24").HorizontalAlignment = -4152
    $p1.Range("F24").HorizontalAlignment = -4152

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: Service Charge / Cyclical / Void and Amount columns narrower, Address wider; amounts right-aligned.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
