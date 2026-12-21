# Print Req A17: "PAYMENT DETAILS" -> "PAYMENT BREAKDOWN" (as on the TEST COPY, 27/10/2026). Run after update_print_req.ps1.
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book)
$ErrorActionPreference = 'Stop'
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    $wb.Unprotect($pw)
    foreach ($n in 'Audit Log', 'Print Req') { $wb.Worksheets.Item($n).Unprotect($pw) }
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }
    $ws = $wb.Worksheets.Item("Print Req")
    if ($ws.Range("A17").Value2 -ne "PAYMENT DETAILS") { throw "A17 isn't PAYMENT DETAILS: $($ws.Range('A17').Value2)" }
    $ws.Range("A17").Value2 = "PAYMENT BREAKDOWN"
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Req", "", "", "", "", "", "Part 1 heading 'PAYMENT DETAILS' renamed 'PAYMENT BREAKDOWN'.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
