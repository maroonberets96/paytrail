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
    $dates = $p1.Range("G12").Formula.Substring(1); $refs = $p1.Range("H12").Formula.Substring(1)
    if ($dates -notmatch 'AC19' -or $refs -notmatch 'AD19') { throw "Row 12 not as expected" }

    # Invoice date and invoice no share G12:H12: "Distributed" puts the date at the left edge and the
    # invoice no at the right edge, so a long invoice no can use the empty space instead of wrapping.
    # Spaces inside the invoice no become non-breaking so it stays one piece.
    $p1.Range("H12").ClearContents()
    $p1.Range("G12:H12").Merge()
    $p1.Range("G12").Formula = "=TRIM($dates&`" `"&SUBSTITUTE($refs,`" `",CHAR(160)))"
    $c = $p1.Range("G12:H12")
    $c.HorizontalAlignment = -4117; $c.WrapText = $true; $c.ShrinkToFit = $false; $c.IndentLevel = 0
    $c.Font.Size = 11; $c.Font.Bold = $true

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: invoice no uses the space beside the invoice date instead of wrapping.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
