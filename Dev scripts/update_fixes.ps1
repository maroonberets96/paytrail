param([Parameter(Mandatory)][string]$pw, [string]$live = ".\PayTrail Register.xlsm")
$ErrorActionPreference = 'Stop'
$scratch = Split-Path -Parent $MyInvocation.MyCommand.Path
Copy-Item -LiteralPath $live -Destination (Join-Path $scratch ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($live)
    $xl.EnableEvents = $false
    $p1 = $wb.Worksheets.Item("Print Part 1"); $p1.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)

    # Left-hand signature / date lines start clear of their labels and end where they did
    foreach ($k in 1, 3, 5, 7, 9) {
        $ln = $p1.Shapes.Item("SignLine$k"); $right = $ln.Left + $ln.Width
        $ln.Left = $p1.Range("B1").Left + 14; $ln.Width = $right - $ln.Left
    }

    # Staff Expense / Board Member line dates as dd/mm/yy so they fit the column
    foreach ($r in 19..23) {
        $f = $p1.Range("D$r").Formula
        if ($f -notmatch "AC$r") { throw "D$r not as expected" }
        $p1.Range("D$r").Formula = $f.Replace("`$AA`$7,AC$r,", "`$AA`$7,IF(INDEX(tblPay[Inv / Meeting Date],`$AA$r)=`"`",`"`",TEXT(INDEX(tblPay[Inv / Meeting Date],`$AA$r),`"dd/mm/yy`")),")
    }

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: left signature lines clear of their labels; Staff Expense / Board Member line dates shown as dd/mm/yy.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
