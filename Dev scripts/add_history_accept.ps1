# Lets Admins deal with a changed imported history inside the register, without scripts:
#  - a hidden History Snapshot tab keeps a copy of the OLD- rows each time the history check is recorded,
#    so the register can say exactly which rows were deleted, changed (which field, old -> new) or added
#  - Re-protect sheets (End Maintenance): if OLD- rows changed, lists them, asks why (a word or two is
#    enough) and the Admin's PIN, logs each change with the reason and re-records the history check
#  - Accept History Change button on the Users tab (Admins) does the same at any other time
#  - the Integrity Check message lists the changes and says what to do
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
function SetCode($cm, [string]$code) { $cm.DeleteLines(1, $cm.CountOfLines); $cm.AddFromString($code.TrimEnd("`r", "`n")) }

$reqLocksAdd = @'

' ---------- imported history: what changed ----------
' Each time the history check is recorded, a copy of the OLD- rows goes on the hidden History Snapshot
' tab, so the register can say exactly which rows were deleted, changed or added since.

' True when the imported history still matches the value recorded on Req Locks
Public Function HistoryMatches() As Boolean
    Application.Calculate
    HistoryMatches = (CStr(LocksSheet.Cells(HISTORY_ROW, K_FP).Value) = HistoryFingerprint())
End Function

Private Function SnapSheet() As Worksheet
    On Error Resume Next
    Set SnapSheet = ThisWorkbook.Worksheets("History Snapshot")
End Function

' OLD- rows as text, up to Date Paid; row 1 holds the column headings
Private Function CurrentHistory() As Variant
    Dim lo As ListObject, data As Variant, i As Long, j As Long, lastCol As Long, n As Long, out() As String, keep() As Long
    Set lo = PayTable
    lastCol = lo.ListColumns("Date Paid").Index
    data = lo.DataBodyRange.Resize(, lastCol).Value
    ReDim keep(1 To UBound(data, 1))
    For i = 1 To UBound(data, 1)
        If Left$(CStr(data(i, 1)), 4) = "OLD-" Then n = n + 1: keep(n) = i
    Next i
    ReDim out(1 To n + 1, 1 To lastCol)
    For j = 1 To lastCol
        out(1, j) = lo.ListColumns(j).Name
    Next j
    For i = 1 To n
        For j = 1 To lastCol
            out(i + 1, j) = Norm(data(keep(i), j))
        Next j
    Next i
    CurrentHistory = out
End Function

Public Sub RecordHistorySnapshot()
    Dim ws As Worksheet, h As Variant
    Set ws = SnapSheet
    If ws Is Nothing Then Exit Sub
    h = CurrentHistory()
    ws.Cells.Clear
    With ws.Range("A1").Resize(UBound(h, 1), UBound(h, 2))
        .NumberFormat = "@"
        .Value = h
    End With
End Sub

Private Function RowKey(ByRef v As Variant, ByVal r As Long) As String
    Dim j As Long, s As String
    For j = 1 To UBound(v, 2)
        s = s & CStr(v(r, j)) & "|"
    Next j
    RowKey = s
End Function

' A value as people read it: dates dd/mm/yyyy, amounts in pounds
Private Function ShowVal(ByVal field As String, ByVal s As String) As String
    If s = "" Then
        ShowVal = "(blank)"
    ElseIf s Like "####-##-##" Then
        ShowVal = Mid$(s, 9, 2) & "/" & Mid$(s, 6, 2) & "/" & Left$(s, 4)
    ElseIf field = "Amount" And IsNumeric(s) Then
        ShowVal = Chr$(163) & Format$(CDbl(s), "#,##0.00")
    Else
        ShowVal = s
    End If
End Function

' "OLD-2026-0142 (Acme Maintenance Ltd, INV-2026-0042, £800.00)"
Private Function HistLabel(ByRef v As Variant, ByVal r As Long) As String
    Dim j As Long, s As String
    For j = 1 To UBound(v, 2)
        If CStr(v(r, j)) <> "" Then
            Select Case CStr(v(1, j))
                Case "Payee", "Inv / Ref No": s = s & ", " & v(r, j)
                Case "Amount": s = s & ", " & ShowVal("Amount", CStr(v(r, j)))
            End Select
        End If
    Next j
    HistLabel = CStr(v(r, 1)) & IIf(s = "", "", " (" & Mid$(s, 3) & ")")
End Function

' How the OLD- rows differ from the snapshot. Each item: Array(kind, req no, field, old, new, label).
' Empty when there is no snapshot to compare with.
Public Function HistoryChanges() As Collection
    Dim c As New Collection, ws As Worksheet, snap As Variant, cur As Variant, i As Long, j As Long, k As String
    Dim remain As Object, curLeft As New Collection, oldLeft As New Collection, ci As Variant, n As Long, o As Long

    Set HistoryChanges = c
    Set ws = SnapSheet
    If ws Is Nothing Then Exit Function
    If IsEmpty(ws.Range("A1").Value) Then Exit Function
    snap = ws.UsedRange.Value
    cur = CurrentHistory()
    If UBound(snap, 2) <> UBound(cur, 2) Then
        c.Add Array("Columns", "", "", "", "", "The Payments columns have changed since the history was recorded, so the register can't say which rows changed.")
        Exit Function
    End If
    For j = 1 To UBound(cur, 2)
        If CStr(snap(1, j)) <> cur(1, j) Then
            c.Add Array("Columns", "", "", "", "", "The Payments columns have changed since the history was recorded, so the register can't say which rows changed.")
            Exit Function
        End If
    Next j

    ' rows that are still there unchanged cancel out
    Set remain = CreateObject("Scripting.Dictionary")
    For i = 2 To UBound(snap, 1)
        k = RowKey(snap, i)
        remain(k) = remain(k) + 1
    Next i
    For i = 2 To UBound(cur, 1)
        k = RowKey(cur, i)
        If remain.Exists(k) Then
            If remain(k) > 0 Then remain(k) = remain(k) - 1 Else curLeft.Add i
        Else
            curLeft.Add i
        End If
    Next i
    For i = 2 To UBound(snap, 1)
        k = RowKey(snap, i)
        If remain(k) > 0 Then oldLeft.Add i: remain(k) = remain(k) - 1
    Next i

    ' a row left over on both sides with the same Req No was changed; otherwise it was added or deleted
    For Each ci In curLeft
        o = 0
        For n = 1 To oldLeft.Count
            If CStr(snap(oldLeft(n), 1)) = CStr(cur(ci, 1)) Then o = oldLeft(n): oldLeft.Remove n: Exit For
        Next n
        If o = 0 Then
            c.Add Array("Added", CStr(cur(ci, 1)), "", "", "", HistLabel(cur, ci))
        Else
            For j = 1 To UBound(cur, 2)
                If CStr(snap(o, j)) <> CStr(cur(ci, j)) Then
                    c.Add Array("Changed", CStr(cur(ci, 1)), CStr(cur(1, j)), CStr(snap(o, j)), CStr(cur(ci, j)), HistLabel(snap, o))
                End If
            Next j
        End If
    Next ci
    For Each ci In oldLeft
        c.Add Array("Deleted", CStr(snap(ci, 1)), "", "", "", HistLabel(snap, ci))
    Next ci
End Function

Private Function DescribeChange(ByVal ch As Variant) As String
    Select Case ch(0)
        Case "Deleted": DescribeChange = "Deleted: " & ch(5)
        Case "Added": DescribeChange = "Added: " & ch(5)
        Case "Changed": DescribeChange = "Changed: " & ch(5) & " - " & ch(2) & " " & ShowVal(ch(2), ch(3)) & " -> " & ShowVal(ch(2), ch(4))
        Case Else: DescribeChange = ch(5)
    End Select
End Function

' The changes as lines for a message, at most maxLines of them
Public Function ListChanges(ByVal changes As Collection, ByVal maxLines As Long) As String
    Dim i As Long, s As String, d As String
    If changes.Count = 0 Then
        ListChanges = "   (The register can't tell exactly which rows changed.)" & vbCrLf
        Exit Function
    End If
    For i = 1 To changes.Count
        If i > maxLines Then
            s = s & "   ...and " & (changes.Count - maxLines) & " more." & vbCrLf
            Exit For
        End If
        d = DescribeChange(changes(i))
        If Len(d) > 140 Then d = Left$(d, 137) & "..."
        s = s & "   " & d & vbCrLf
    Next i
    ListChanges = s
End Function

' Shows exactly what changed, asks why and for the Admin's PIN, then logs each change and
' re-records the history check. True when accepted.
Public Function ReviewHistoryChange(ByVal title As String) As Boolean
    Dim changes As Collection, reason As String, ch As Variant, i As Long
    Set changes = HistoryChanges()
    If MsgBox("These imported history (OLD-) rows have changed:" & vbCrLf & vbCrLf & ListChanges(changes, 6) & vbCrLf & _
              "Only accept this if you know why. If nobody knows, click No and tell the Deputy CEO, and don't approve payments until it's been checked." & vbCrLf & vbCrLf & _
              "Accept the change?", vbYesNo + vbExclamation + vbDefaultButton2, title) <> vbYes Then Exit Function
    reason = Trim$(InputBox("Why was this changed? A word or two is fine, for example: duplicate invoice, not paid, typo.", title))
    If reason = "" Then Exit Function
    If Not Security.RequirePin("accept the change to the imported history") Then Exit Function

    If changes.Count = 0 Then
        AuditLog.WriteLog "History change accepted", PaySheet.Name, "", "OLD- (imported history)", detail:=reason
    End If
    For Each ch In changes
        i = i + 1
        If i > MAX_LOGGED Then
            AuditLog.WriteLog "History change accepted", PaySheet.Name, "", "OLD- (imported history)", , , , _
                "...and " & (changes.Count - MAX_LOGGED) & " more changes. " & reason
            Exit For
        End If
        Select Case ch(0)
            Case "Changed"
                AuditLog.WriteLog "History change accepted", PaySheet.Name, "", CStr(ch(1)), CStr(ch(2)), ShowVal(ch(2), ch(3)), ShowVal(ch(2), ch(4)), reason
            Case "Deleted"
                AuditLog.WriteLog "History change accepted", PaySheet.Name, "", CStr(ch(1)), "Row deleted", CStr(ch(5)), "", reason
            Case "Added"
                AuditLog.WriteLog "History change accepted", PaySheet.Name, "", CStr(ch(1)), "Row added", "", CStr(ch(5)), reason
            Case Else
                AuditLog.WriteLog "History change accepted", PaySheet.Name, "", "OLD- (imported history)", , , , CStr(ch(5)) & " " & reason
        End Select
    Next ch
    RecordHistoryBaseline
    ReviewHistoryChange = True
End Function

' Button on the Users tab (Admins)
Public Sub AcceptHistoryChange()
    If Not Security.RequireRole("Admin", "accept a change to the imported history") Then Exit Sub
    If HistoryMatches() Then
        MsgBox "The imported history (OLD- rows) hasn't changed, so there's nothing to accept.", vbInformation, "Accept History Change"
        Exit Sub
    End If
    If ReviewHistoryChange("Accept History Change") Then
        AutoSave.SaveNow
        MsgBox "Done. The Integrity Check will accept the imported history again, and each change is in the Audit Log with your reason.", vbInformation, "Accept History Change"
    End If
End Sub
'@

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    $u = $wb.Worksheets.Item("Users"); foreach ($n in 'Users', 'Audit Log', 'Req Locks') { $wb.Worksheets.Item($n).Unprotect($pw) }
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }
    $vb = $wb.VBProject.VBComponents

    # 1. ReqLocks: snapshot, comparison, review and button; the snapshot is refreshed whenever the check is recorded
    $cm = $vb.Item("ReqLocks").CodeModule
    $code = $cm.Lines(1, $cm.CountOfLines)
    if ($code -match 'HistoryChanges') { throw "Already added" }
    $code = Swap $code "Private Const K_PC As Long = 6, K_FP As Long = 7, K_UBY As Long = 8, K_UAT As Long = 9, K_REASON As Long = 10`r`n" `
        "Private Const K_PC As Long = 6, K_FP As Long = 7, K_UBY As Long = 8, K_UAT As Long = 9, K_REASON As Long = 10`r`nPrivate Const MAX_LOGGED As Long = 200      ' history changes logged one by one; any more are counted`r`n"
    $code = Swap $code "              Security.PcLogin, HistoryFingerprint(), `"`", `"`", `"`")`r`nEnd Sub`r`n" `
        ("              Security.PcLogin, HistoryFingerprint(), `"`", `"`", `"`")`r`n    RecordHistorySnapshot`r`nEnd Sub`r`n" + (Crlf $reqLocksAdd))
    $code = Swap $code '        problems.Add "The imported history (OLD- rows) has been changed since it was locked."' (Crlf @'
        problems.Add "The imported history (OLD- rows) has been changed since it was locked:" & vbCrLf & ListChanges(HistoryChanges(), 5) & _
                     "   If this was done on purpose, an Admin can click Accept History Change on the Users tab. If nobody knows why, tell the Deputy CEO."
'@).TrimEnd("`r", "`n")
    SetCode $cm $code

    # 2. Security: Re-protect sheets reviews any change to the imported history first
    $cm = $vb.Item("Security").CodeModule
    $code = $cm.Lines(1, $cm.CountOfLines)
    $code = Swap $code ("Public Sub EndMaintenance()`r`n    If Not RequireRole(`"Admin`", `"re-protect the sheets`") Then Exit Sub`r`n    Maintenance = False`r`n") (Crlf @'
Public Sub EndMaintenance()
    If Not RequireRole("Admin", "re-protect the sheets") Then Exit Sub
    ' OLD- rows deleted or changed: show exactly what, and accept it now with a reason if it was deliberate
    If Not ReqLocks.HistoryMatches() Then ReqLocks.ReviewHistoryChange "Imported history changed"
    Maintenance = False

'@)
    SetCode $cm $code
    $xl.Run("Security.ShowCaption")                       # compiles Security; fails here if it has an error
    if (-not $xl.Run("ReqLocks.HistoryMatches")) { throw "History check doesn't match before the change - sort that out first" }

    # 3. Hidden History Snapshot tab, filled from the history as it is now (which matches the check)
    $wb.Unprotect($pw)
    $snap = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
    $snap.Name = "History Snapshot"
    $snap.Visible = 2
    $xl.Run("ReqLocks.RecordHistorySnapshot")
    $nChanges = $xl.Run("ReqLocks.HistoryChanges").Count()
    if ($nChanges -ne 0) { throw "Snapshot compares with $nChanges differences straight after recording" }
    "Snapshot rows: $($snap.UsedRange.Rows.Count - 1)"

    # 4. Button under Add User, same style as the others; Users tab note mentions it
    $src = $u.Shapes.Item("btnAddUser")
    $dup = $src.Duplicate()
    $dup.Name = "btnAcceptHistory"
    $dup.Left = $src.Left; $dup.Top = $src.Top + ($src.Top - $u.Shapes.Item("btnMaintOff").Top)
    $dup.OnAction = "AcceptHistoryChange"
    $dup.TextFrame.Characters().Text = "Accept History Change"
    $a2 = $u.Range("A2")
    $a2.Value2 = [string](Swap $a2.Text 'reset PINs, maintenance.' 'reset PINs, maintenance, and accept deliberate changes to the imported history.')

    $xl.Run("AuditLog.WriteLog", "Register updated", "Users", "", "", "", "", "", "Imported history: the register now lists exactly which OLD- rows were deleted, changed or added (hidden History Snapshot tab). Re-protect sheets and the new Accept History Change button (Admins, PIN) ask why, log each change with the reason and re-record the check. Integrity Check message lists the changes.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
