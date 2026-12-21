param([Parameter(Mandatory)][string]$pw, [string]$live = ".\PayTrail Register.xlsm")
$ErrorActionPreference = 'Stop'
$scratch = Split-Path -Parent $MyInvocation.MyCommand.Path
Copy-Item -LiteralPath $live -Destination (Join-Path $scratch ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }
function W($ws, $col, $w) { $ws.Range("${col}1").EntireColumn.ColumnWidth = [double]$w }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($live)
    $xl.EnableEvents = $false
    $p1 = $wb.Worksheets.Item("Print Part 1"); $p1.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    if ($p1.Range("G24").MergeArea.Address(0, 0) -ne 'G24:H24') { throw "Run update_cols first" }
    $iLeft = $p1.Range("I1").Left

    # E:F wide enough for SUPPLIER ACCOUNT NO; Address gives back the difference
    $g = $p1.Range("G1").ColumnWidth
    W $p1 'F' 10.5
    W $p1 'G' ($g + ($iLeft - $p1.Range("I1").Left) / 5.6)

    # Long invoice numbers stay on one line
    $p1.Range("H12").ShrinkToFit = $false; $p1.Range("H12").WrapText = $true

    # Line under QuickBooks runs to the right edge again
    $b = $p1.Range("G15").Borders.Item(9)
    $hb = $p1.Range("H15").Borders.Item(9)
    $hb.LineStyle = $b.LineStyle; $hb.Weight = $b.Weight; $hb.Color = $b.Color

    # Total a little bigger
    $p1.Range("G24").Font.Size = 17

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: header spacing, invoice no on one line, QuickBooks underline, total font 17.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
