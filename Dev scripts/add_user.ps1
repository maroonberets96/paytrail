param([Parameter(Mandatory)][string]$pw, [string]$live = ".\PayTrail Register.xlsm")
$ErrorActionPreference = 'Stop'
$scratch = Split-Path -Parent $MyInvocation.MyCommand.Path
Copy-Item -LiteralPath $live -Destination (Join-Path $scratch ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }

$sub = @'

' Button on the Users tab (Admins). Adds a person in the first empty row; they choose
' their own PIN the first time they sign in.
Public Sub AddUser()
    Dim ws As Worksheet, r As Long, freeRow As Long, userName As String, roles As String

    If Not RequireRole("Admin", "add a user") Then Exit Sub
    Set ws = UsersSheet
    userName = Trim$(InputBox("Full name of the new user, as it should appear in the Audit Log:", "Add User"))
    If userName = "" Then Exit Sub
    If UserRow(userName) > 0 Then
        MsgBox userName & " is already on the Users tab. If they've left and come back, set Active to Y.", vbExclamation, "Add User"
        Exit Sub
    End If
    For r = USERS_FIRST To USERS_LAST
        If Trim$(CStr(ws.Cells(r, U_NAME).Value)) = "" Then freeRow = r: Exit For
    Next r
    If freeRow = 0 Then
        MsgBox "The Users tab is full. Rows are never reused, so ask for more rows to be added.", vbExclamation, "Add User"
        Exit Sub
    End If
    Select Case MsgBox("Should " & userName & " be an Admin as well as a Preparer?" & vbCrLf & vbCrLf & _
                       "Admins can unlock any requisition, verify bank details, reset PINs and add users.", _
                       vbYesNoCancel + vbQuestion + vbDefaultButton2, "Add User")
        Case vbYes: roles = "Preparer, Admin"
        Case vbNo: roles = "Preparer"
        Case Else: Exit Sub
    End Select
    If Not RequirePin("add " & userName & " as a user") Then Exit Sub

    PutUser freeRow, U_NAME, userName
    PutUser freeRow, U_ROLES, roles
    PutUser freeRow, U_ACTIVE, "Y"
    PutUser freeRow, U_TRIES, 0
    AuditLog.WriteLog "User added", "Users", ws.Cells(freeRow, U_NAME).Address(0, 0), detail:=userName & " (" & roles & ")"
    AutoSave.SaveNow
    MsgBox userName & " has been added (" & roles & ")." & vbCrLf & vbCrLf & _
           "They choose their own PIN the first time they sign in, so make sure it's really them who signs in first.", _
           vbInformation, "Add User"
End Sub
'@

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($live)
    $xl.EnableEvents = $false
    $u = $wb.Worksheets.Item("Users"); $u.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)

    $cm = $wb.VBProject.VBComponents.Item("Security").CodeModule
    if ($cm.Find("Public Sub AddUser", 1, 1, $cm.CountOfLines, 200, $false, $false, $false)) { throw "AddUser already exists" }
    $line = 0
    for ($i = 1; $i -le $cm.CountOfLines; $i++) { if ($cm.Lines($i, 1) -like "' ---------- sheet protection ----------*") { $line = $i; break } }
    if ($line -eq 0) { throw "Couldn't find where to add AddUser" }
    $cm.InsertLines($line, $sub.TrimStart("`r", "`n") + "`r`n")
    $xl.Run("Security.ShowCaption")   # compiles the module; fails here if the new code has an error

    # Button under End Maintenance, same style as the others
    $src = $u.Shapes.Item("btnMaintOff")
    $dup = $src.Duplicate()
    $dup.Name = "btnAddUser"
    $dup.Left = $src.Left; $dup.Top = $src.Top + ($src.Top - $u.Shapes.Item("btnMaintOn").Top)
    $dup.OnAction = "AddUser"
    $dup.TextFrame.Characters().Text = "Add User"

    $xl.Run("AuditLog.WriteLog", "Register updated", "Users", "", "", "", "", "", "Added an Add User button on the Users tab (Admins only, PIN needed).")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
