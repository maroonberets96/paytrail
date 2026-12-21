# Re-records the imported-history check (Req Locks!G5) after OLD- rows were deliberately removed or changed,
# and logs why. Only run when the change to the history has been confirmed as correct.
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book, [Parameter(Mandatory)][string]$reason)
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
    foreach ($n in 'Req Locks', 'Audit Log') { $wb.Worksheets.Item($n).Unprotect($pw) }
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }
    $rl = $wb.Worksheets.Item("Req Locks")
    $xl.Calculate()
    $g5 = $rl.Range("G5").Text
    if ($xl.Run("ReqLocks.HistoryFingerprint") -eq $g5) { throw "History check already matches: nothing to do" }

    # Lock fingerprints must not move: only the history value is re-recorded
    $before = @{}
    for ($r = 6; $r -le $rl.UsedRange.Rows.Count + $rl.UsedRange.Row; $r++) {
        $q = $rl.Range("A$r").Text
        if ($q -like 'REQ-*' -and $rl.Range("C$r").Text -eq 'Locked') { $before[$q] = $xl.Run("ReqLocks.Fingerprint", $q) }
    }

    $xl.Run("ReqLocks.RecordHistoryBaseline")
    $xl.Calculate()
    if ($xl.Run("ReqLocks.HistoryFingerprint") -ne $rl.Range("G5").Text) { throw "History check still does not match after re-recording" }
    foreach ($q in $before.Keys) { if ($xl.Run("ReqLocks.Fingerprint", $q) -ne $before[$q]) { throw "Fingerprint changed for $q" } }
    $xl.Run("AuditLog.WriteLog", "History baseline re-recorded", "Req Locks", "", "OLD- (imported history)", "", "", "", $reason)
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done. Locks checked: $($before.Count)"
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
