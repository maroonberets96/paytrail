# Office Renovation (03/11/2026):
#  1. Payments: new Y/N column "Office Renovation" after Void (same Y/N drop-down)
#  2. Print Req: a line marked Y gets "Office Renovation" on its own line under the description;
#     N or blank shows nothing. Hidden helper AI19:AI23.
#  3. ReqLocks: column editable on a line before it's locked (LineFields); counted in the lock
#     fingerprint only when filled in, so existing locks still match
#  4. Imported history check re-recorded (the new column sits before Date Paid)
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book, [switch]$noSave)
$ErrorActionPreference = 'Stop'
$backupDir = Join-Path $env:TEMP "PayTrail register backups"
New-Item -ItemType Directory -Force $backupDir | Out-Null
Copy-Item -LiteralPath $book -Destination (Join-Path $backupDir ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }
function Swap([string]$f, [string]$old, [string]$new) {
    $n = ([regex]::Matches($f, [regex]::Escape($old))).Count
    if ($n -ne 1) { throw "Expected 1 match, found ${n}: $($old.Substring(0, [math]::Min(60, $old.Length)))" }
    $f.Replace($old, $new)
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    foreach ($ws in $wb.Worksheets) { $ws.Unprotect($pw) }
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }
    $pay = $wb.Worksheets.Item("Payments"); $p = $wb.Worksheets.Item("Print Req"); $rl = $wb.Worksheets.Item("Req Locks")
    $lo = $pay.ListObjects.Item("tblPay")
    $xl.Calculate()
    if ($xl.Run("ReqLocks.HistoryFingerprint") -ne $rl.Range("G5").Text) { throw "History check doesn't match before starting" }
    foreach ($c in $lo.ListColumns) { if ($c.Name -eq 'Office Renovation') { throw "Office Renovation column already there" } }
    $void = $lo.ListColumns.Item("Void")
    if ($lo.ListColumns.Item($void.Index + 1).Name -ne 'Notes') { throw "Notes doesn't follow Void" }
    if ($p.Range("AI18:AI23").Formula -join '' -ne '' -or $p.Range("B19").Formula -notlike '*Category: *') { throw "Print Req not as expected" }

    # Lock fingerprints must not move
    $before = @{}
    $last = $rl.Cells($rl.Rows.Count, 1).End(-4162).Row
    for ($r = 6; $r -le $last; $r++) {
        $q = $rl.Range("A$r").Text
        if ($q -like 'REQ-*' -and -not $before.ContainsKey($q)) { $before[$q] = $xl.Run("ReqLocks.Fingerprint", $q) }
    }

    # 1. Payments column, formatted like Void
    $col = $pay.Range($pay.Cells(1, $void.Range.Column + 1), $pay.Cells(1, $void.Range.Column + 1)).EntireColumn
    $col.Insert(-4161, 0)                                         # shift right, format from left
    $new = $lo.ListColumns.Item($void.Index + 1)
    $new.Name = "Office Renovation"
    $void.Range.Copy() | Out-Null
    $new.Range.PasteSpecial(-4122) | Out-Null                     # formats
    $xl.CutCopyMode = 0
    $new.DataBodyRange.ClearContents() | Out-Null
    $v = $new.DataBodyRange.Validation; $v.Delete()
    $v.Add(3, 1, 1, "=YNList"); $v.IgnoreBlank = $true; $v.InCellDropdown = $true
    $v.ErrorTitle = "Office Renovation"; $v.ErrorMessage = "Pick Y or N."
    $pay.Columns.Item($new.Range.Column).ColumnWidth = 12
    $new.Range.Cells(1, 1).WrapText = $true
    $e2 = [string]$pay.Range("E2").Value2
    $old = "Mark Service Charge / Cyclical / Void (Y/N) on every line - they print on the form."
    if ($e2.Contains($old)) { $pay.Range("E2").Value2 = $e2.Replace($old, $old + " Office Renovation (Y/N) only prints when Y.") }

    # 2. Print Req: helper AI, appended under the description
    foreach ($r in 19..23) {
        $p.Range("AI$r").Formula = "=IF(`$AA$r=`"`",`"`",IF(UPPER(TRIM(INDEX(tblPay[Office Renovation],`$AA$r)&`"`"))=`"Y`",`"Office Renovation`",`"`"))"
        $b = $p.Range("B$r"); $b.Formula = $b.Formula + "&IF(AI$r=`"`",`"`",CHAR(10)&AI$r)"
    }
    $p.Columns.Item("AI").Hidden = $true

    # 3. ReqLocks
    $cm = $wb.VBProject.VBComponents.Item("ReqLocks").CodeModule
    $code = $cm.Lines(1, $cm.CountOfLines)
    $code = Swap $code '"Amount", "Service Charge", "Cyclical", "Void", "Notes")' '"Amount", "Service Charge", "Cyclical", "Void", "Office Renovation", "Notes")'
    $acLine = '        If Norm(ws.Cells(r, PayCol("Account No")).Value) <> "" Then s = s & "AC:" & Norm(ws.Cells(r, PayCol("Account No")).Value) & "|"'
    $code = Swap $code $acLine ($acLine + "`r`n" + '        ' + "' Office Renovation was added later too: same rule" + "`r`n" + '        If Norm(ws.Cells(r, PayCol("Office Renovation")).Value) <> "" Then s = s & "OR:" & Norm(ws.Cells(r, PayCol("Office Renovation")).Value) & "|"')
    $cm.DeleteLines(1, $cm.CountOfLines); $cm.AddFromString($code.TrimEnd("`r", "`n"))

    $xl.Calculate()
    foreach ($q in $before.Keys) { if ($xl.Run("ReqLocks.Fingerprint", $q) -ne $before[$q]) { throw "Fingerprint changed for $q" } }

    # 4. History check (new column is before Date Paid)
    $xl.Run("ReqLocks.RecordHistoryBaseline")
    $xl.Calculate()
    if ($xl.Run("ReqLocks.HistoryFingerprint") -ne $rl.Range("G5").Text) { throw "History check doesn't match after re-recording" }
    $xl.Run("ReqLocks.ApplyAllLocks")
    $xl.Run("Module1.FitLineRows")

    $xl.Run("AuditLog.WriteLog", "Register updated", "Payments", "", "", "Office Renovation", "", "", "New Office Renovation (Y/N) column after Void; lines marked Y show 'Office Renovation' under the description on Print Req. History check re-recorded for the new column.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if ($noSave) { "Checks passed (not saved). Locks checked: $($before.Count)"; $wb.Close($false); $wb = $null; return }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done. Locks checked: $($before.Count)"
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
