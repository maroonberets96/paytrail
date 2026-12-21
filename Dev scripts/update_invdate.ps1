param([Parameter(Mandatory)][string]$pw, [string]$live = ".\PayTrail Register.xlsm")
$ErrorActionPreference = 'Stop'
$scratch = Split-Path -Parent $MyInvocation.MyCommand.Path
Copy-Item -LiteralPath $live -Destination (Join-Path $scratch ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))

function Fmt($ws, $from, $to) { $ws.Range($from).Copy() | Out-Null; $ws.Range($to).PasteSpecial(-4122) | Out-Null }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($live)
    $xl.EnableEvents = $false
    $p1 = $wb.Worksheets.Item("Print Part 1")
    $p1.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    $dates = $p1.Range("E12").Formula; $refs = $p1.Range("G12").Formula
    if ($dates -notmatch 'AC19') { throw "E12 isn't the invoice date" }

    # Invoice date moves from E:F to G (under Request Type); invoice no moves to H (under Full / Part)
    $p1.Range("E11:H12").UnMerge()
    $p1.Range("E11:H12").ClearContents()
    Fmt $p1 "E14" "E11"; Fmt $p1 "E14" "F11"; Fmt $p1 "E15" "E12"; Fmt $p1 "E15" "F12"
    Fmt $p1 "G7" "G11"; Fmt $p1 "G8" "G12"; Fmt $p1 "H7" "H11"; Fmt $p1 "H8" "H12"
    $xl.CutCopyMode = $false
    $p1.Range("E11:F11").Merge(); $p1.Range("E12:F12").Merge()
    $p1.Range("G11").Formula = '=IF(OR($AA$1="",$AA$7),"","INVOICE DATE")'
    $p1.Range("G12").Formula = $dates
    $p1.Range("H11").Formula = '=IF(OR($AA$1="",$AA$7),"",UPPER(INDEX(tblLabels[Col 3],$AA$3)))'
    $p1.Range("H12").Formula = $refs
    $p1.Range("G12:H12").NumberFormat = 'General'
    $p1.Range("G12:H12").WrapText = $true

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: top-right box now says INVOICE DATE (under Request Type) with the invoice no under Full / Part.")
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false)
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
