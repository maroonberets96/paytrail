param([Parameter(Mandatory)][string]$pw, [string]$live = ".\PayTrail Register.xlsm")
$ErrorActionPreference = 'Stop'
$scratch = Split-Path -Parent $MyInvocation.MyCommand.Path
Copy-Item -LiteralPath $live -Destination (Join-Path $scratch ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }
function Fmt($ws, $from, $to) { $ws.Range($from).Copy() | Out-Null; $ws.Range($to).PasteSpecial(-4122) | Out-Null }
# Sets a column's width so that the next column starts at $edge (points)
function EdgeAt($ws, $col, $next, $edge) {
    for ($i = 0; $i -lt 8; $i++) {
        $diff = $edge - $ws.Range("${next}1").Left
        if ([math]::Abs($diff) -lt 0.5) { break }
        $ws.Range("${col}1").EntireColumn.ColumnWidth = [double]($ws.Range("${col}1").ColumnWidth + $diff / 5.6)
    }
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($live)
    $xl.EnableEvents = $false
    $p1 = $wb.Worksheets.Item("Print Part 1"); $p1.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    if ($p1.Range("C14").Text -ne 'BANK ACCOUNT NO') { throw "Row 14 not as expected" }

    # Columns: B ends under the "TO" of PLEASE ISSUE AN ONLINE PAYMENT TO; A:C keeps its total width
    $dLeft = $p1.Range("D1").Left
    $target = $p1.Range("C1").Left * 0.925 - 2.7
    $p1.Range("A1").EntireColumn.ColumnWidth = 8.2
    EdgeAt $p1 'B' 'C' $target
    EdgeAt $p1 'C' 'D' $dLeft
    if ($p1.Range("B1").Width -lt 76) { throw "Column B too narrow for BANK ACCOUNT NO" }

    # Sort code in A, bank account no in B right-aligned (ends under "TO")
    $acc = $p1.Range("C15").Formula
    $p1.Range("A14:D15").UnMerge()
    Fmt $p1 "A14" "B14"; Fmt $p1 "A15" "B15"
    $xl.CutCopyMode = $false
    $p1.Range("C14:D15").ClearContents()
    $p1.Range("C14:D14").ClearFormats(); $p1.Range("C15:D15").ClearFormats()
    Fmt $p1 "E14" "C14:D14"; Fmt $p1 "E15" "C15:D15"
    $xl.CutCopyMode = $false
    $p1.Range("B14").Value2 = 'BANK ACCOUNT NO'
    $p1.Range("B15").Formula = $acc
    $p1.Range("B14:B15").HorizontalAlignment = -4152
    $p1.Range("A14:A15").HorizontalAlignment = -4131

    # QuickBooks: label and Posted line up under INVOICE DATE (G); Paid lines up with the right edge (H)
    $p1.Range("G14:H15").UnMerge()
    Fmt $p1 "G15" "H15"
    $xl.CutCopyMode = $false
    $p1.Range("G14").Value2 = 'QUICKBOOKS'; $p1.Range("H14").ClearContents()
    $p1.Range("G15").Value2 = [string][char]0x2610 + ' Posted'
    $p1.Range("H15").Value2 = [string][char]0x2610 + ' Paid'
    $p1.Range("G14:G15").HorizontalAlignment = -4131
    $p1.Range("H15").HorizontalAlignment = -4152
    $p1.Range("G14:H15").IndentLevel = 0
    $p1.Range("A18").WrapText = $false; $p1.Range("A18").ShrinkToFit = $true

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: bank account no beside the sort code (ends under PAYMENT TO); QuickBooks Posted / Paid aligned with the columns above.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
