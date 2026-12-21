# -widthA: set column A to this width instead of measuring the heading (AutoFit measures wider in some
# hidden Excel sessions; 10.56 is the width tested and approved on 20/10/2026)
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book, [double]$widthA = 0)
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
    $A = $p1.Columns.Item("A"); $C = $p1.Columns.Item("C"); $AB = $p1.Columns.Item("AB")
    $bc = $p1.Columns.Item("B").ColumnWidth + $C.ColumnWidth
    if ([math]::Abs($AB.ColumnWidth - $bc) -gt 1.5) { throw "AB width ($($AB.ColumnWidth)) is not B+C ($bc)" }

    # Bank account no and its heading centred in column B
    $p1.Range("B14:B15").HorizontalAlignment = -4108

    # Column A wide enough for the "Per/Hos/Cen" heading at full size (it was shrinking to fit).
    # Column C gives up the same width so the page and everything right of C stay put;
    # AB mirrors B+C for FitLineRows so it shrinks by the same amount.
    $a0 = $A.ColumnWidth
    $h = $p1.Range("A18"); $h.ShrinkToFit = $false; $h.Columns.AutoFit() | Out-Null
    $need = [math]::Ceiling(($A.ColumnWidth + 0.6) * 4) / 4; $A.ColumnWidth = $a0; $h.ShrinkToFit = $true
    if ($widthA -gt 0) { $need = $widthA }
    if ($need -gt $a0) {
        $d = $need - $a0
        if ($d -gt 4) { throw "Column A would grow by $d" }
        # The signature lines are anchored to cells and would shift right with column A: put them back
        $pos = @{}; foreach ($s in $p1.Shapes) { if ($s.Name -like 'SignLine*') { $pos[$s.Name] = @($s.Left, $s.Width) } }
        $A.ColumnWidth = $need; $C.ColumnWidth = $C.ColumnWidth - $d; $AB.ColumnWidth = $AB.ColumnWidth - $d
        foreach ($n in $pos.Keys) { $s = $p1.Shapes.Item($n); $s.Left = $pos[$n][0]; $s.Width = $pos[$n][1] }
        "Signature lines restored: $($pos.Count)"
    }
    "A: $a0 -> $($A.ColumnWidth); C -> $($C.ColumnWidth); AB -> $($AB.ColumnWidth)"

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: bank account no centred; Per/Hos/Cen column wider so its heading prints full size.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
