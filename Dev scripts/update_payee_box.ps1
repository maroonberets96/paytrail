param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book, [ValidateSet('soft', 'accent', 'outline')][string]$style = 'accent')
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
    $p1 = $wb.Worksheets.Item("Print Part 1"); $p1.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    if ($p1.Range("A11").Text -ne 'PLEASE ISSUE AN ONLINE PAYMENT TO' -or $p1.Range("A14").Text -ne 'SORT CODE') { throw "Rows 11-15 not as expected" }

    # Payee + bank details panel (A10:D15): the details the signatories check before paying.
    $box = $p1.Range("A10:D15")
    $orange = $p1.Range("A17").Borders.Item(9).Color          # the orange section underline
    $tint = 0xF7FBFE                                           # pale peach (BGR), lighter than the table header
    $none = -4142
    foreach ($i in 7, 8, 9, 10, 11, 12) { $box.Borders.Item($i).LineStyle = $none }
    $p1.Range("A13:D13").Borders.Item(8).LineStyle = $none     # old payee/bank divider, inside the panel now
    $p1.Range("A16:D16").Borders.Item(8).LineStyle = $none     # grey line under the panel: the panel edge replaces it
    switch ($style) {
        'soft'    { $box.Interior.Color = $tint }
        'accent'  { $box.Interior.Color = $tint; $e = $box.Borders.Item(7); $e.LineStyle = 1; $e.Weight = 4; $e.Color = $orange }
        'outline' { $box.Interior.ColorIndex = $none; foreach ($i in 7, 8, 9, 10) { $e = $box.Borders.Item($i); $e.LineStyle = 1; $e.Weight = 2; $e.Color = $orange } }
    }
    # Keep text off the panel edge; with an outline, also keep the Utility supplier account no off its right edge
    $indent = 'A11', 'A12', 'A14', 'A15'; if ($style -eq 'outline') { $indent += 'E11', 'E12' }
    foreach ($a in $indent) { $p1.Range($a).IndentLevel = 1 }

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: payee and bank details in a panel ($style).")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done ($style)."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
