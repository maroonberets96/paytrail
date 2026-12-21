# Replaces the InvoiceAttach module in a register with InvoiceAttach.bas (after add_invoice_attach.ps1 has been run),
#  logs the change with -note, and saves. Run with nobody in the register.
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book, [Parameter(Mandatory)][string]$module,
      [Parameter(Mandatory)][string]$note, [switch]$noSave)
$ErrorActionPreference = 'Stop'
$backupDir = Join-Path $env:TEMP "PayTrail register backups"
New-Item -ItemType Directory -Force $backupDir | Out-Null
Copy-Item -LiteralPath $book -Destination (Join-Path $backupDir ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    $wb.Unprotect($pw)
    foreach ($n in 'Audit Log', 'Print Req') { $wb.Worksheets.Item($n).Unprotect($pw) }
    $chainBefore = Chain $xl
    $im = $wb.VBProject.VBComponents.Item("InvoiceAttach").CodeModule
    $im.DeleteLines(1, $im.CountOfLines)
    $im.AddFromString((Get-Content -LiteralPath $module -Raw))
    $xl.Run("Module1.FitLineRows")
    $xl.Run("InvoiceAttach.InvFileName", "C:\a\b.pdf") | Out-Null
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Req", "", "", "", "", "", $note)
    if ((Chain $xl) -ne $chainBefore) { throw "Audit Log check changed: $(Chain $xl)" }
    if ($noSave) { "Checks passed (not saved)."; $wb.Close($false); $wb = $null; return }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
