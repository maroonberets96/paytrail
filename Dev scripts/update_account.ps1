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
    foreach ($n in 'Payments', 'Print Part 1', 'Lists', 'Req Locks', 'Audit Log') { $wb.Worksheets.Item($n).Unprotect($pw) }
    $pay = $wb.Worksheets.Item("Payments"); $lo = $pay.ListObjects.Item("tblPay")
    $p1 = $wb.Worksheets.Item("Print Part 1")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }
    $xl.Calculate()
    $historyOk = ($xl.Run("ReqLocks.HistoryFingerprint") -eq $wb.Worksheets.Item("Req Locks").Range("G5").Text)
    if (-not $historyOk) { throw "Imported history check fails before starting" }

    # Lock fingerprints before, to prove they don't move
    $locks = $wb.Worksheets.Item("Req Locks"); $last = $locks.Cells($locks.Rows.Count, 1).End(-4162).Row
    $before = @{}
    foreach ($r in 6..$last) { $q = $locks.Cells($r, 1).Text; if ($q -like 'REQ-*') { $before[$q] = $xl.Run("ReqLocks.Fingerprint", $q) } }

    # 1. VBA: Account No is a line field; it only enters the fingerprint when filled in, so existing locks still match
    $cm = $wb.VBProject.VBComponents.Item("ReqLocks").CodeModule
    $code = $cm.Lines(1, $cm.CountOfLines); $old = $code
    $code = $code.Replace('LineFields = Array("Per/Hos/Cen", "Inv / Ref No", ', 'LineFields = Array("Per/Hos/Cen", "Inv / Ref No", "Account No", ')
    $code = $code.Replace("            s = s & Norm(ws.Cells(r, PayCol(CStr(f))).Value) & `"|`"`r`n        Next f`r`n", "            s = s & Norm(ws.Cells(r, PayCol(CStr(f))).Value) & `"|`"`r`n        Next f`r`n        ' Account No (Utility) was added later: only counted when filled in, so older locks still match`r`n        If Norm(ws.Cells(r, PayCol(`"Account No`")).Value) <> `"`" Then s = s & `"AC:`" & Norm(ws.Cells(r, PayCol(`"Account No`")).Value) & `"|`"`r`n")
    if (($code.Split([string[]]@('"Account No"'), 'None').Count - 1) -ne 3) { throw "ReqLocks edit failed" }
    $cm.DeleteLines(1, $cm.CountOfLines); $cm.AddFromString($code.TrimEnd())

    # 2. Payments: Account No column after Inv / Ref No
    $col = $lo.ListColumns.Add($lo.ListColumns.Item("Inv / Ref No").Index + 1)
    $col.Name = "Account No"
    $col.DataBodyRange.NumberFormat = '@'
    $col.Range.EntireColumn.ColumnWidth = $lo.ListColumns.Item("Inv / Ref No").Range.EntireColumn.ColumnWidth
    $xl.Calculate()
    $xl.Run("ReqLocks.ApplyAllLocks")

    # Utility's ref column is now just the invoice no
    $lab = $wb.Worksheets.Item("Lists").ListObjects.Item("tblLabels")
    $types = $lab.ListColumns.Item("Request Type").DataBodyRange.Value2
    for ($i = 1; $i -le $types.GetLength(0); $i++) { if ($types[$i, 1] -eq 'Utility') { $lab.ListColumns.Item("Col 3").DataBodyRange.Cells($i, 1).Value2 = 'Inv No' } }

    # 3. Print Part 1: SUPPLIER ACCOUNT NO top right for Utility (E11:F11 is free)
    foreach ($r in 19..23) { $p1.Range("AH$r").Formula = "=IF(`$AA$r=`"`",`"`",INDEX(tblPay[Account No],`$AA$r)&`"`")" }
    $a = ($(foreach ($r in 19..23) { "IF(AND(AH$r<>`"`",SUMPRODUCT(--(AH`$19:AH$r=AH$r))=1),`", `"&AH$r,`"`")" }) -join '&')
    $p1.Range("E11").Formula = '=IF(AND($AA$1<>"",$G$8="Utility"),"SUPPLIER ACCOUNT NO","")'
    $p1.Range("E12").NumberFormat = 'General'
    $p1.Range("E12").Formula = "=IF(AND(`$AA`$1<>`"`",`$G`$8=`"Utility`"),MID($a,3,200),`"`")"
    $p1.Range("E12:F12").WrapText = $true

    # 4. Column headings of the payment lines centred
    $p1.Range("A18:H18").HorizontalAlignment = -4108

    # 5. Re-record the imported-history check (the new column is inside it) and log
    $xl.Calculate()
    $xl.Run("ReqLocks.RecordHistoryBaseline")
    foreach ($q in $before.Keys) { if ($xl.Run("ReqLocks.Fingerprint", $q) -ne $before[$q]) { throw "Fingerprint changed for $q" } }
    $xl.Run("AuditLog.WriteLog", "Register updated", "Payments", "", "", "", "", "", "Added Account No column (Utility) after Inv / Ref No; Part 1 form shows SUPPLIER ACCOUNT NO top right for Utility; line headings centred. Imported-history check re-recorded because the new column is part of it (no history values changed). Existing lock fingerprints unchanged.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact after" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false)
    "Done. Locks checked: " + ($before.Keys -join ', ')
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
