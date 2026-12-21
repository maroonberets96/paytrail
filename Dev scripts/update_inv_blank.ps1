param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book)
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
    $p1 = $wb.Worksheets.Item("Print Part 1"); $p1.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    $f = $p1.Range("G12").Formula
    $m = [regex]::Match($f, '^=TRIM\((.+?)&" "&SUBSTITUTE\((.+),"\s?",CHAR\(160\)\)\)$')
    if (-not $m.Success -or $m.Groups[1].Value -notmatch 'AC19' -or $m.Groups[2].Value -notmatch 'AD19') { throw "G12 not as expected" }
    if ($p1.Range("AC12").Formula -ne '' -or $p1.Range("AD12").Formula -ne '') { throw "AC12/AD12 not empty" }

    # G12:H12 uses "Distributed" alignment: date at the left edge, invoice no at the right edge.
    # With only one of them there is a single word, which Distributed centres. A non-breaking space
    # stands in for the missing one so the other stays on its own side.
    $p1.Range("AC12").Formula = "=TRIM($($m.Groups[1].Value))"
    $p1.Range("AD12").Formula = "=$($m.Groups[2].Value)"
    $p1.Range("AC12:AD12").Style = $p1.Range("AC19").Style
    $p1.Range("AC12:AD12").Font.Color = $p1.Range("AC19").Font.Color
    $p1.Range("G12").Formula = '=IF(AND(AC12="",AD12=""),"",IF(AC12="",CHAR(160),AC12)&" "&IF(AD12="",CHAR(160),SUBSTITUTE(AD12," ",CHAR(160))))'

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: invoice date stays left and invoice no stays right when only one of them is filled in.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
