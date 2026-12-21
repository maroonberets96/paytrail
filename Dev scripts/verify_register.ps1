# Read-only health check (the pieces of the Integrity Check, without its MsgBox): Audit Log chain, imported history
#  check, and every locked Req against its lock. Opens the file read-only; nothing is saved.
param([Parameter(Mandatory)][string]$book)
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book, 0, $true)
    $chain = try { [string]$xl.Run("AuditLog.CheckLogChain") } catch { "" }
    "Audit Log chain: " + $(if ($chain -eq '') { 'intact' } else { $chain })
    $hist = [string]$xl.Run("ReqLocks.HistoryFingerprint")
    "History check: " + $(if ($hist -eq [string]$wb.Worksheets.Item('Req Locks').Range('G5').Value2) { 'matches' } else { 'DIFFERENT' })
    $lk = $wb.Worksheets.Item('Req Locks'); $last = $lk.Cells($lk.Rows.Count, 1).End(-4162).Row
    $reqs = @(); foreach ($r in 1..$last) { $v = [string]$lk.Cells($r, 1).Value2; if ($v -like 'REQ-*' -and $reqs -notcontains $v) { $reqs += $v } }
    $ok = 0; $bad = @(); $unlocked = @()
    foreach ($q in $reqs) {
        $rev = ''; $fp = ''; $by = ''; $at = ''
        $isLocked = $xl.Run("ReqLocks.LockRow", $q)
        $state = [string]$lk.Cells($isLocked, 3).Value2
        if ($state -ne 'Locked') { $unlocked += "$q ($state)"; continue }
        if ([string]$xl.Run("ReqLocks.Fingerprint", $q) -eq [string]$lk.Cells($isLocked, 7).Value2) { $ok++ } else { $bad += $q }
    }
    "Locked Reqs matching their lock: $ok; not matching: " + $(if ($bad) { $bad -join ', ' } else { 'none' })
    "Currently unlocked: " + $(if ($unlocked) { $unlocked -join ', ' } else { 'none' })
    $wb.Close($false)
}
finally { $xl.Quit() }
