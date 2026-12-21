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
    # Side panel starts in column J, clear of the form (A:H)
    $left = $p1.Range("J1").Left + 6
    foreach ($n in 'txtHowTo', 'btnSaveAsPDF', 'txtStatus', 'txtWarnings') { $p1.Shapes.Item($n).Left = $left }
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Print Part 1: How to Use panel, Save as PDF button and status boxes moved to column J so they don't cover the form.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false)
    "Done. Panel left = $left (form ends at " + ($p1.Range("I1").Left) + ")"
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
