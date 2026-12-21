# Status moves on automatically when a PDF is saved (22/10/2026):
#  - Save Part 1 as PDF  -> 02 Prepared for Signature
#  - Save Part 2 as PDF  -> 04 Sent - Bankline Authorisation
# Only ever forwards: On Hold, Cancelled or a later status is left alone. Logged in the Audit Log as an edit.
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

$advance = @'

' After a PDF is saved: moves the requisition's status on to the one in the Status list starting with
' code (e.g. "02"), unless it's already there or further on, on hold or cancelled.
' Returns the new status, or "" when it was left as it was.
Private Function AdvanceStatus(ByVal reqNo As String, ByVal code As String) As String
    Dim c As Range, item As Range, oldS As String, newS As String, ev As Boolean
    For Each item In ThisWorkbook.names("StatusList").RefersToRange.Cells
        If Left$(CStr(item.Value), 2) = code Then newS = CStr(item.Value)
    Next item
    If newS = "" Then Exit Function
    Set c = ReqLocks.PaySheet.Cells(ReqLocks.ReqRows(reqNo)(1), ReqLocks.PayCol("Status"))
    oldS = Trim$(CStr(c.Value))
    If oldS = "On Hold" Or oldS = "Cancelled" Or Val(Left$(oldS, 2)) >= Val(code) Then Exit Function
    ev = Application.EnableEvents
    Application.EnableEvents = False
    c.Value = newS
    Application.EnableEvents = ev
    AuditLog.WriteLog "Edited", ReqLocks.PaySheet.Name, c.Address(False, False), reqNo, "Status", oldS, newS, "Set automatically when the PDF was saved"
    AdvanceStatus = newS
End Function
'@

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }
    $list = @($wb.Names.Item("StatusList").RefersToRange.Value2 | ForEach-Object { "$_" })
    if (-not ($list -like '02 *') -or -not ($list -like '04 *')) { throw "Status list has no 02 / 04 status: $($list -join ', ')" }

    $cm = $wb.VBProject.VBComponents.Item("Module1").CodeModule
    $code = $cm.Lines(1, $cm.CountOfLines)
    if ($code -match 'AdvanceStatus') { throw "Already added" }

    # Part 1
    $code = Swap $code ("    Dim target As String, status As String, payee As String, msg As String`r`n") `
        ("    Dim target As String, status As String, payee As String, msg As String, newStatus As String`r`n")
    $code = Swap $code (Crlf @'
    AuditLog.WriteLog IIf(reprint, "Part 1 PDF saved again", "Part 1 PDF saved"), "Print Part 1", , reqNo, , , "Rev " & rev, target
    AutoSave.SaveNow
    MsgBox "Saved:" & vbCrLf & target & vbCrLf & vbCrLf & reqNo & " is locked (Rev " & rev & ", ref " & ReqLocks.ShortRef(fp) & ").", _
           vbInformation, "Save as PDF"
'@) (Crlf @'
    AuditLog.WriteLog IIf(reprint, "Part 1 PDF saved again", "Part 1 PDF saved"), "Print Part 1", , reqNo, , , "Rev " & rev, target
    newStatus = AdvanceStatus(reqNo, "02")
    AutoSave.SaveNow
    MsgBox "Saved:" & vbCrLf & target & vbCrLf & vbCrLf & reqNo & " is locked (Rev " & rev & ", ref " & ReqLocks.ShortRef(fp) & ")." & _
           IIf(newStatus = "", "", vbCrLf & "Status: " & newStatus & "."), vbInformation, "Save as PDF"
'@)

    # Part 2
    $code = Swap $code ("    Dim fileName As String, target As String`r`n`r`n    Set ws = ThisWorkbook.Worksheets(`"Print Part 2`")") `
        ("    Dim fileName As String, target As String, newStatus As String`r`n`r`n    Set ws = ThisWorkbook.Worksheets(`"Print Part 2`")")
    $code = Swap $code (Crlf @'
    AuditLog.WriteLog "Part 2 PDF saved", "Print Part 2", , reqNo, , , "Rev " & rev, target
    AutoSave.SaveNow
    MsgBox "Saved:" & vbCrLf & target, vbInformation, "Save as PDF"
'@) (Crlf @'
    AuditLog.WriteLog "Part 2 PDF saved", "Print Part 2", , reqNo, , , "Rev " & rev, target
    newStatus = AdvanceStatus(reqNo, "04")
    AutoSave.SaveNow
    MsgBox "Saved:" & vbCrLf & target & IIf(newStatus = "", "", vbCrLf & vbCrLf & "Status: " & newStatus & "."), vbInformation, "Save as PDF"
'@)

    $code = $code.TrimEnd("`r", "`n") + "`r`n" + (Crlf $advance).TrimEnd("`r", "`n")
    $cm.DeleteLines(1, $cm.CountOfLines); $cm.AddFromString($code)
    $xl.Run("Module1.FitLineRows")                       # compiles Module1; fails here if it has an error

    $xl.Run("AuditLog.WriteLog", "Register updated", "Payments", "", "", "", "", "", "Status moves on automatically: Save Part 1 as PDF sets 02 Prepared for Signature, Save Part 2 as PDF sets 04 Sent - Bankline Authorisation (only forwards; On Hold and Cancelled left alone).")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
