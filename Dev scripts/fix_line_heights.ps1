# Print Req line heights (03/11/2026): the hidden AB helper that sizes each payment line was set from the
# widths of the UNUSED columns among D:G, but the description spreads into the columns next to it (D, E, ...).
# When a wide column such as Address is the unused one, AB came out wider than the printed description,
# so Excel under-counted the wrapped lines and text could be cut off (seen on Staff Expense with
# Office Renovation). AB is now sized to the description's printed width, measured in points.
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book)
$ErrorActionPreference = 'Stop'
$backupDir = Join-Path $env:TEMP "PayTrail register backups"
New-Item -ItemType Directory -Force $backupDir | Out-Null
Copy-Item -LiteralPath $book -Destination (Join-Path $backupDir ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }

$old = '    ws.Columns("AB").ColumnWidth = ws.Columns("B").ColumnWidth + ws.Columns("C").ColumnWidth - 1 + extra'
$new = @'
    ' AB as wide as the description prints, less about one character (as before), measured in points
    Dim target As Double, pass As Long
    target = ws.Range("B19").MergeArea.Width - 5.5
    For pass = 1 To 3
        ws.Columns("AB").ColumnWidth = Application.WorksheetFunction.Max(1, ws.Columns("AB").ColumnWidth * target / ws.Range("AB19").Width)
    Next pass
'@

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    foreach ($n in 'Print Req', 'Audit Log') { $wb.Worksheets.Item($n).Unprotect($pw) }
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }
    $cm = $wb.VBProject.VBComponents.Item("Module1").CodeModule
    $code = $cm.Lines(1, $cm.CountOfLines)
    $n = ([regex]::Matches($code, [regex]::Escape($old))).Count
    if ($n -ne 1) { throw "Expected 1 match of the AB width line, found $n" }
    $code = $code.Replace($old, $new.Replace("`r`n", "`n").Replace("`n", "`r`n").TrimEnd("`r", "`n"))
    $cm.DeleteLines(1, $cm.CountOfLines); $cm.AddFromString($code.TrimEnd("`r", "`n"))
    [void]$xl.Run("Module1.FitLineRows")
    $p = $wb.Worksheets.Item("Print Req")
    "B19 prints $([math]::Round($p.Range('B19').MergeArea.Width,1))pt, AB19 now $([math]::Round($p.Range('AB19').Width,1))pt"
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Req", "", "", "", "", "", "Payment line heights: hidden helper now matches the description's printed width, so long descriptions are no longer cut off when a wide column (e.g. Address) is dropped.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
