# Unlocks one requisition exactly as the Unlock Req button does (lock row marked Unlocked, Lock column, cell locks,
#  Audit Log "Req unlocked"), with a stated reason. A Preparer then saves it as PDF again (next Rev), which re-locks it.
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book, [Parameter(Mandatory)][string]$req,
      [Parameter(Mandatory)][string]$by, [Parameter(Mandatory)][string]$reason, [switch]$noSave)
$ErrorActionPreference = 'Stop'
$backupDir = Join-Path $env:TEMP "PayTrail register backups"
New-Item -ItemType Directory -Force $backupDir | Out-Null
Copy-Item -LiteralPath $book -Destination (Join-Path $backupDir ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }
$vba = @'
Public Function DoUnlock(ByVal reqNo As String, ByVal who As String, ByVal reason As String) As String
    Dim rev As String, fp As String, lockedBy As String, lockedAt As String, r As Long, row As Variant, ws As Worksheet
    If Not ReqLocks.LockInfo(reqNo, rev, fp, lockedBy, lockedAt) Then DoUnlock = "not locked": Exit Function
    Set ws = ReqLocks.LocksSheet
    r = ReqLocks.LockRow(reqNo)
    ws.Cells(r, 3).Value = "Unlocked"
    ws.Cells(r, 8).Value = who
    ws.Cells(r, 9).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    ws.Cells(r, 10).Value = reason
    For Each row In ReqLocks.ReqRows(reqNo)
        ReqLocks.PaySheet.Cells(row, ReqLocks.PayCol("Lock")).Value = "Unlocked (was Rev " & rev & ")"
        ReqLocks.ApplyRowLock CLng(row)
    Next row
    AuditLog.WriteLog "Req unlocked", "Payments", , reqNo, , "Rev " & rev, , reason
    DoUnlock = "Rev " & rev
End Function
'@
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    $wb.Unprotect($pw)
    foreach ($n in 'Audit Log', 'Payments', 'Req Locks') { $wb.Worksheets.Item($n).Unprotect($pw) }
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting: $(Chain $xl)" }
    $tmp = $wb.VBProject.VBComponents.Add(1); $tmp.Name = 'zzUnlockTemp'; $tmp.CodeModule.AddFromString($vba)
    $res = [string]$xl.Run("zzUnlockTemp.DoUnlock", $req, $by, $reason)
    $wb.VBProject.VBComponents.Remove($tmp)
    if ($res -notlike 'Rev *') { throw "Unlock failed: $res" }
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if ($noSave) { "Checks passed (not saved). Unlocked $req ($res)."; $wb.Close($false); $wb = $null; return }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done. Unlocked $req ($res)."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
