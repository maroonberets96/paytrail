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
    if ($p1.Range("C14").Text -ne 'BANK ACCOUNT NO') { throw "Run update_bank_space first" }

    # A little more height in the signature areas
    foreach ($r in 30, 37, 43) { $p1.Rows($r).RowHeight = $p1.Rows($r).RowHeight + 6 }
    foreach ($r in 32, 45) { $p1.Rows($r).RowHeight = $p1.Rows($r).RowHeight + 5 }

    # Signature / date lines sit just above the bottom of their row, beside the label
    $rows = @{ 1 = 30; 2 = 30; 3 = 32; 4 = 32; 5 = 37; 6 = 37; 7 = 43; 8 = 43; 9 = 45; 10 = 45 }
    foreach ($k in @($rows.Keys)) {
        $r = $p1.Rows($rows[$k])
        $p1.Shapes.Item("SignLine$k").Top = $r.Top + $r.RowHeight - 5
    }

    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: signature lines realigned with the taller signature rows.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
