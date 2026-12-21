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

    # Posted and Paid side by side in G15, with proper tick boxes (Wingdings 2 square) in the form's own font
    $c = $p1.Range("G15")
    $p1.Range("H15").Clear()
    $c.WrapText = $false; $c.ShrinkToFit = $false; $c.IndentLevel = 0; $c.HorizontalAlignment = -4131
    $box = [string][char]0xA3
    $c.Value2 = "$box Posted      $box Paid"
    $font = $p1.Range("G12").Font.Name
    $c.Font.Name = $font; $c.Font.Size = 9; $c.Font.Bold = $false
    foreach ($pos in 1, ($c.Value2.IndexOf($box, 1) + 1)) {
        $ch = $c.Characters($pos, 1); $ch.Font.Name = 'Wingdings 2'; $ch.Font.Size = 11
    }

    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: QuickBooks Posted and Paid tick boxes side by side.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
