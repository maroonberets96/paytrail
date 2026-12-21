param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book)
$ErrorActionPreference = 'Stop'
$backupDir = Join-Path $env:TEMP "PayTrail register backups"
New-Item -ItemType Directory -Force $backupDir | Out-Null
Copy-Item -LiteralPath $book -Destination (Join-Path $backupDir ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }
function Swap([string]$f, [string]$old, [string]$new, [int]$times) {
    $n = ([regex]::Matches($f, [regex]::Escape($old))).Count
    if ($n -ne $times) { throw "Expected '$old' $times time(s), found $n" }
    $f.Replace($old, $new)
}
# Invoice no with spaces, dashes, slashes, dots and underscores taken out, upper case
function Norm([string]$x) { "SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER($x),`" `",`"`"),`"-`",`"`"),`"/`",`"`"),`".`",`"`"),`"_`",`"`")" }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    $pay = $wb.Worksheets.Item("Payments"); $pay.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    $lo = $pay.ListObjects.Item("tblPay")

    # 1. Duplicate invoice check ignores spacing/punctuation: "INV-123", "inv 123" and "INV/123" all match
    $chk = $lo.ListColumns.Item("Check").DataBodyRange
    $f = $chk.Cells(1, 1).Formula
    $f = Swap $f '[@[Inv / Ref No]]<>""' "$(Norm '[@[Inv / Ref No]]')<>`"`"" 2
    $f = Swap $f '([Inv / Ref No]=[@[Inv / Ref No]])' "($(Norm '[Inv / Ref No]')=$(Norm '[@[Inv / Ref No]]'))" 2
    $chk.Formula = $f

    # 2. Warning (not a block): another Req for the same payee with the same total and an invoice date
    #    or prepared date within 60 days. Catches resubmitted invoices with a new or missing number.
    $flg = $lo.ListColumns.Item("Flags").DataBodyRange
    $g = $flg.Cells(1, 1).Formula
    $same = 'IF(AND(N([@[Req Total]])>0,[@[Req Status]]<>"Cancelled"),IF(' +
        'IF(ISNUMBER([@[Inv / Meeting Date]]),COUNTIFS([Req Payee],[@Payee],[Line],1,[Req Total],[@[Req Total]],[Req Status],"<>Cancelled",[Inv / Meeting Date],">="&([@[Inv / Meeting Date]]-60),[Inv / Meeting Date],"<="&([@[Inv / Meeting Date]]+60))-1,0)+' +
        'IF(ISNUMBER([@[Date Prepared]]),COUNTIFS([Req Payee],[@Payee],[Line],1,[Req Total],[@[Req Total]],[Req Status],"<>Cancelled",[Date Prepared],">="&([@[Date Prepared]]-60),[Date Prepared],"<="&([@[Date Prepared]]+60))-1,0)' +
        '>0,"; Same amount as another Req for this payee within 60 days - check it is not a duplicate",""),"")'
    $g = Swap $g '&IF(LEFT([@Lock],8)="Unlocked"' "&$same&IF(LEFT([@Lock],8)=`"Unlocked`"" 1
    $flg.Formula = $g

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Payments", "", "", "", "", "", "Duplicate checks: invoice no compared without spaces/punctuation; new warning for same payee and amount within 60 days.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
