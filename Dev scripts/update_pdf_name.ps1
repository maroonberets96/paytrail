# PDF file name (05/11/2026): drop " - Part 1 and 2" and " Rev B" etc. from the file name.
#  e.g. REQ-2026-0023 - Acme Ltd - 910 - Part 1 and 2 Rev B.pdf -> REQ-2026-0023 - Acme Ltd - 910.pdf
#  Print Req!J10 (txtStatus shows it through AB1), the Rev line in SavePart1AsPDF and the comment in Module1.
#  Rev stays in the PDF footer, on the lock and in the Audit Log. A new Rev now suggests the same name as the old one, so if
#  it's saved in the same folder the "already exists. Replace it?" prompt appears (No cancels the save, nothing is locked).
#  PDFs already saved keep their names. Run after update_print_req.ps1 (needs the Print Req tab).
#  Each step is skipped if already done (the TEST COPY had the Part 1 and 2 step before the Rev step).
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book, [switch]$noSave)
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
    $wb.Unprotect($pw)
    foreach ($n in 'Audit Log', 'Print Req') { $wb.Worksheets.Item($n).Unprotect($pw) }
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }

    # File name formula
    $ws = $wb.Worksheets.Item("Print Req")
    $f = [string]$ws.Range("J10").Formula
    $tail = '&" - Part 1 and 2")'
    if ($f.EndsWith($tail)) { $ws.Range("J10").Formula = $f.Substring(0, $f.Length - $tail.Length) + ')' }
    elseif ($f -match 'Part 1') { throw "J10 isn't as expected: $f" }

    # Comment in Module1
    $cm = $wb.VBProject.VBComponents.Item("Module1").CodeModule
    $old = 'REQ-2026-0001 - ABC Plumbing - Part 1 and 2.pdf'
    $hits = @(1..$cm.CountOfLines | Where-Object { $cm.Lines($_, 1).Contains($old) })
    if ($hits.Count -gt 1) { throw "Expected 1 comment line with the example name, found $($hits.Count)" }
    if ($hits.Count -eq 1) { $cm.ReplaceLine($hits[0], $cm.Lines($hits[0], 1).Replace($old, 'REQ-2026-0001 - ABC Plumbing.pdf')) }

    # Rev no longer added to the file name
    $revLine = 'If rev <> "A" Then fileName = fileName & " Rev " & rev'
    $hits = @(1..$cm.CountOfLines | Where-Object { $cm.Lines($_, 1).Trim() -eq $revLine })
    if ($hits.Count -ne 1) { throw "Expected 1 Rev file name line, found $($hits.Count)" }
    $cm.DeleteLines($hits[0], 1)

    $xl.Calculate()
    $xl.Run("Module1.FitLineRows")                       # compiles Module1; fails here if it has an error
    if (([string]$ws.Range("J10").Text) -match 'Part 1') { throw "J10 still says Part 1: $($ws.Range('J10').Text)" }
    if ($cm.Lines(1, $cm.CountOfLines) -match 'fileName\s*&\s*" Rev ') { throw "Rev still added to the file name" }
    if ($cm.Lines(1, $cm.CountOfLines) -notmatch 'txt = "&8&K8C8C8CRev " & rev') { throw "Rev footer line not as expected" }

    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Req", "", "", "", "", "", "PDF file name no longer has ' - Part 1 and 2' or ' Rev B' etc. Rev stays in the PDF footer. PDFs already saved keep their names.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if ($noSave) { "Checks passed (not saved)."; $wb.Close($false); $wb = $null; return }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
