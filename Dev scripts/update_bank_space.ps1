param([Parameter(Mandatory)][string]$pw, [string]$live = ".\PayTrail Register.xlsm")
$ErrorActionPreference = 'Stop'
$scratch = Split-Path -Parent $MyInvocation.MyCommand.Path
Copy-Item -LiteralPath $live -Destination (Join-Path $scratch ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }
function Fmt($ws, $from, $to) { $ws.Range($from).Copy() | Out-Null; $ws.Range($to).PasteSpecial(-4122) | Out-Null }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($live)
    $xl.EnableEvents = $false
    $p1 = $wb.Worksheets.Item("Print Part 1"); $p1.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    if ($p1.Range("A14").MergeArea.Address(0, 0) -ne 'A14:C14') { throw "Row 14 not as expected" }

    # Bank account next to the sort code: A:B sort code, C:D bank account no
    $acc = $p1.Range("E15").Formula
    $p1.Range("A14:C15").UnMerge()
    Fmt $p1 "A14" "C14:D14"; Fmt $p1 "A15" "C15:D15"
    $xl.CutCopyMode = $false
    $p1.Range("A14:B14").Merge(); $p1.Range("A15:B15").Merge()
    $p1.Range("C14").Value2 = 'BANK ACCOUNT NO'; $p1.Range("C14:D14").Merge()
    $p1.Range("C15").Formula = $acc; $p1.Range("C15:D15").Merge()
    $p1.Range("E14:F15").ClearContents()

    # Utility account label
    $p1.Range("E11").Formula = $p1.Range("E11").Formula.Replace('"ACCOUNT NO"', '"SUPPLIER ACCOUNT NO"')

    # Less white space: narrower side margins (bigger form), and the spare height goes to the signature areas
    $ps = $p1.PageSetup
    $ps.LeftMargin = $xl.InchesToPoints(0.3); $ps.RightMargin = $xl.InchesToPoints(0.3)
    foreach ($r in 30, 37, 43) { $p1.Rows($r).RowHeight = $p1.Rows($r).RowHeight + 8 }
    foreach ($r in 25, 34, 39) { $p1.Rows($r).RowHeight = $p1.Rows($r).RowHeight + 4 }

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: bank account no next to the sort code; Utility label SUPPLIER ACCOUNT NO; narrower side margins and taller signature areas to use the page.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
