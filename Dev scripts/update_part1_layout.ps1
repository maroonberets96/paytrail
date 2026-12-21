# Part 1 form tidy-up (21/10/2026):
#  1. Unused payment lines are hidden, so the total sits under the last line (FitLineRows)
#  2. Any of Service Charge / Cyclical / Void / Address (Date / Receipt Ref / Notes for Staff Expense /
#     Board Member) that no line uses is dropped: the description takes its space and the columns in
#     use move up next to Amount. Their formulas are kept as text in AJ18:AM23 and put back each time
#  3. Right-hand header block (invoice date / ref no, QuickBooks) without its own grey dividers
#  4. TOTAL as a small label directly above the amount (G24:H24 label, G25:H25 amount)
#  5. One type scale: labels 9, text 10.5, Req No / payee 14, "Part 1" / total 18
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book)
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
function Crlf([string]$s) { $s.Replace("`r`n", "`n").Replace("`n", "`r`n") }

$fitOld = @'
' Makes each payment line on Print Part 1 tall enough for its text, so nothing is cut off.
' Unused lines are made shallower to leave room; the page is still scaled to fit one sheet.
' AB19:AB23 hold a hidden copy of the Description (D:F is merged, and Excel can't autofit merged cells).
Public Sub FitLineRows()
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Print Part 1")
    Application.Calculate
    For r = 19 To 23
        If Len(CStr(ws.Cells(r, "AA").Value)) = 0 Then
            ws.rows(r).RowHeight = 26
        Else
            ws.rows(r).AutoFit
            ws.rows(r).RowHeight = Application.WorksheetFunction.Max(26, ws.rows(r).RowHeight + 6)
        End If
    Next r
End Sub
'@

$fitNew = @'
' Lays out the payment lines on Print Part 1 for the requisition in A8: each line tall enough for its
' text, unused lines hidden (so the total sits under the last line), and any of D:G (Service Charge /
' Cyclical / Void / Address, or Date / Receipt Ref / Notes for Staff Expense / Board Member) that no
' line uses is dropped: the description takes its space and the columns in use move up next to Amount.
' AB19:AB23 hold a hidden copy of the Description (Excel can't autofit merged cells), as wide as it.
Public Sub FitLineRows()
    Dim ws As Worksheet, r As Long, k As Long, used(0 To 3) As Boolean, spare As Long, extra As Double
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Print Part 1")
    For r = 18 To 23
        ArrangeRow ws, r, used, 0
    Next r
    Application.Calculate
    For k = 0 To 3
        For r = 19 To 23
            If Len(CStr(ws.Cells(r, 4 + k).Value)) > 0 Then used(k) = True
        Next r
        If Not used(k) Then spare = spare + 1: extra = extra + ws.Columns(4 + k).ColumnWidth
    Next k
    ' only lines in use are spread: a border doesn't print beside a hidden row merged the same way
    If spare > 0 Then
        For r = 18 To 23
            If r <= 19 Or Len(CStr(ws.Cells(r, "AA").Value)) > 0 Then ArrangeRow ws, r, used, spare
        Next r
    End If
    ws.Columns("AB").ColumnWidth = ws.Columns("B").ColumnWidth + ws.Columns("C").ColumnWidth - 1 + extra
    Application.Calculate
    For r = 19 To 23
        If r > 19 And Len(CStr(ws.Cells(r, "AA").Value)) = 0 Then
            ws.rows(r).Hidden = True
        Else
            ws.rows(r).Hidden = False
            ws.rows(r).AutoFit
            ws.rows(r).RowHeight = Application.WorksheetFunction.Max(26, ws.rows(r).RowHeight + 6)
        End If
    Next r
End Sub

' One row of the lines table. spare = 0: description in B:C, D:G as designed. Otherwise the description
' takes B:C plus the spare columns and the D:G columns in use follow it, in order.
' AJ18:AM23 hold the D:G formulas as text, to put back.
Private Sub ArrangeRow(ByVal ws As Worksheet, ByVal r As Long, ByRef used() As Boolean, ByVal spare As Long)
    Dim alerts As Boolean, e As Variant, src As Border, k As Long, dest As Long, f(0 To 3) As String
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    ws.Range("B" & r).MergeArea.UnMerge
    ws.Range("D" & r & ":G" & r).FormulaR1C1 = ws.Range("AJ" & r & ":AM" & r).Value
    If spare = 0 Then
        ws.Range("B" & r & ":C" & r).Merge
    Else
        ' formulas read back in A1 form so they still point at this line's helpers once moved
        For k = 0 To 3
            f(k) = ws.Cells(r, 4 + k).Formula
        Next k
        ws.Range("D" & r & ":G" & r).ClearContents
        With ws.Range(ws.Cells(r, 2), ws.Cells(r, 3 + spare))
            .Merge
            For Each e In Array(xlEdgeTop, xlEdgeBottom)
                Set src = ws.Range("H" & r).Borders(e)
                With .Borders(e)
                    If src.LineStyle = xlNone Then
                        .LineStyle = xlNone
                    Else
                        .LineStyle = src.LineStyle: .Weight = src.Weight: .Color = src.Color
                    End If
                End With
            Next e
        End With
        dest = 4 + spare
        For k = 0 To 3
            If used(k) Then ws.Cells(r, dest).Formula = f(k): dest = dest + 1
        Next k
    End If
    Application.DisplayAlerts = alerts
End Sub
'@

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    $p = $wb.Worksheets.Item("Print Part 1"); $p.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }
    if ($p.Range("F24").Text -ne 'TOTAL' -or $p.Range("G24").MergeArea.Address($false, $false) -ne 'G24:H24' -or $p.Range("A25").MergeArea.Address($false, $false) -ne 'A25:H25') { throw "Rows 24-25 not as expected" }
    if ($p.Range("B19").MergeArea.Address($false, $false) -ne 'B19:C19' -or $p.Range("AJ19").Formula -ne '') { throw "Lines not as expected" }
    if ($p.Range("AB19").Formula -eq '') { throw "AB19 helper missing" }

    # 2. D:G formulas kept as text (hidden), to restore after the description has been spread
    $p.Range("AJ18:AM23").NumberFormat = "@"
    foreach ($r in 18..23) { foreach ($k in 0..3) { $p.Range("AJ$r").Offset(0, $k).Value2 = [string]$p.Cells($r, 4 + $k).FormulaR1C1 } }
    $p.Columns.Item("AJ:AM").Hidden = $true

    # 5. Type scale: labels 9, text 10.5, Req No / payee 14, "Part 1" / total 18
    $map = @{ '7.5' = 9; '8' = 9; '8.5' = 9; '9' = 9; '9.5' = 10.5; '10' = 10.5; '11' = 10.5; '12' = 10.5; '14' = 14; '16' = 14; '17' = 18 }
    $done = @{}
    foreach ($r in 1..46) { foreach ($c in 1..8) {
        $m = $p.Cells($r, $c).MergeArea; $a = $m.Address($false, $false)
        if ($done[$a]) { continue }; $done[$a] = $true
        $s = $m.Cells(1, 1).Font.Size
        if ($s -is [DBNull] -or $null -eq $s) { $m.Font.Size = 10.5 }
        elseif ($map.ContainsKey([string][double]$s)) { $m.Font.Size = [double]$map[[string][double]$s] }
        else { throw "Unexpected font size $s in $a" } } }
    $p.Range("AB19:AB23").Font.Size = 10.5                                     # helper must match the description
    foreach ($r in 7, 11, 14) { $p.Rows.Item($r).RowHeight = 15 }            # label rows
    $p.Rows.Item(29).RowHeight = 44; $p.Rows.Item(36).RowHeight = 32          # certification wording, now larger

    # Column A wide enough for SORT CODE at the new size; C gives up the same so the page doesn't move.
    # The signature lines move with column A: keep their right ends and start them clear of the larger labels.
    $pos = @{}; foreach ($s in $p.Shapes) { if ($s.Name -like 'SignLine*') { $pos[$s.Name] = @($s.Left, $s.Width) } }
    if ($pos.Count -ne 10) { throw "Expected 10 signature lines, found $($pos.Count)" }
    $bLeft = $p.Range("B1").Left
    $colA = $p.Columns.Item("A"); $colC = $p.Columns.Item("C")
    $colA.ColumnWidth = $colA.ColumnWidth + 2.5; $colC.ColumnWidth = $colC.ColumnWidth - 2.5
    $p.Columns.Item("AB").ColumnWidth = $p.Columns.Item("B").ColumnWidth + $colC.ColumnWidth - 1
    $shift = $p.Range("B1").Left - $bLeft
    foreach ($n in $pos.Keys) { $s = $p.Shapes.Item($n); $s.Left = [single]($pos[$n][0] + $shift); $s.Width = [single]($pos[$n][1] - $shift) }
    "Column A +2.5; signature lines start $([math]::Round($shift, 1))pt further right"

    # Line separators thin rather than hairline: a hairline next to hidden rows doesn't always print
    $grey = $p.Range("A19").Borders.Item(9).Color
    foreach ($r in 19..23) { $e = $p.Range("A${r}:H${r}").Borders.Item(9); $e.LineStyle = 1; $e.Weight = 2; $e.Color = $grey }
    foreach ($r in 20..24) { $e = $p.Range("A${r}:H${r}").Borders.Item(8); $e.LineStyle = 1; $e.Weight = 2; $e.Color = $grey }

    # 3. Right-hand header block without its own dividers (the panel beside it has none)
    $none = -4142
    foreach ($a in 'E12:H12', 'E15:H15') { $p.Range($a).Borders.Item(9).LineStyle = $none }
    foreach ($a in 'E13:H13', 'E16:H16') { $p.Range($a).Borders.Item(8).LineStyle = $none }

    # 4. TOTAL label directly above the amount
    $amtFmt = $p.Range("G24").NumberFormat; $amtColor = $p.Range("G24").Font.Color; $lblColor = $p.Range("A7").Font.Color
    $warnF = $p.Range("A25").Formula
    $p.Range("F24").ClearContents()
    $p.Range("G24:H24").UnMerge(); $p.Range("G24:H24").ClearContents()
    $p.Range("A25:H25").UnMerge(); $p.Range("A25:H25").ClearContents()
    $p.Range("A25:F25").Merge(); $p.Range("A25").Formula = $warnF
    $p.Range("A25:F25").VerticalAlignment = -4108; $p.Range("A25:F25").HorizontalAlignment = 1
    $lbl = $p.Range("G24:H24"); $lbl.Merge(); $lbl.Value2 = "TOTAL"
    $lbl.Font.Size = 9; $lbl.Font.Bold = $true; $lbl.Font.Color = $lblColor; $lbl.HorizontalAlignment = -4152; $lbl.VerticalAlignment = -4107
    $amt = $p.Range("G25:H25"); $amt.Merge(); $amt.Formula = "=SUM(H19:H23)"; $amt.NumberFormat = $amtFmt
    $amt.Font.Name = "Arial"; $amt.Font.Size = 18; $amt.Font.Bold = $true; $amt.Font.Color = $amtColor
    $amt.HorizontalAlignment = -4152; $amt.VerticalAlignment = -4160; $amt.ShrinkToFit = $true
    $p.Rows.Item(24).RowHeight = 24; $p.Rows.Item(25).RowHeight = 28

    # 1 + 2. FitLineRows: hide unused lines, spread the description when D:F aren't used
    $cm = $wb.VBProject.VBComponents.Item("Module1").CodeModule
    $code = $cm.Lines(1, $cm.CountOfLines)
    $code = Swap $code (Crlf $fitOld).TrimEnd("`r", "`n") (Crlf $fitNew).TrimEnd("`r", "`n")
    $cm.DeleteLines(1, $cm.CountOfLines); $cm.AddFromString($code.TrimEnd("`r", "`n"))
    $xl.Run("Module1.FitLineRows")                       # compiles Module1 and lays out the current Req

    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: unused lines hidden; description spreads across Service Charge / Cyclical / Void when none are used; no dividers in the right-hand header block; TOTAL label above the amount; font sizes made consistent and slightly larger.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
