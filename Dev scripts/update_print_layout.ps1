param([Parameter(Mandatory)][string]$pw, [string]$live = ".\PayTrail Register.xlsm")
$ErrorActionPreference = 'Stop'
$scratch = Split-Path -Parent $MyInvocation.MyCommand.Path

Copy-Item -LiteralPath $live -Destination (Join-Path $scratch ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))

function Fmt($ws, $from, $to) { $ws.Range($from).Copy() | Out-Null; $ws.Range($to).PasteSpecial(-4122) | Out-Null }
function YN($x) { "IF($x&`"`"=`"`",`"`",IF(UPPER($x&`"`")=`"Y`",`"Yes`",IF(UPPER($x&`"`")=`"N`",`"No`",$x&`"`")))" }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($live)
    $xl.EnableEvents = $false
    $p1 = $wb.Worksheets.Item("Print Part 1")
    $p1.Unprotect($pw); $wb.Worksheets.Item("Audit Log").Unprotect($pw)
    if ($p1.Range("AA7").Formula -ne '') { throw "AA7 not empty - already updated?" }
    foreach ($a in 'E7','E8','E11','E12','E14','E15') { if ($p1.Range($a).Formula -ne '') { throw "$a not empty" } }

    # Staff Expense / Board Member keep date + ref on each line; other types show them top-right
    $p1.Range("AA7").Formula = '=OR($G$8="Staff Expense",$G$8="Board Member")'

    # Columns: A Per/Hos/Cen | B:C description | D Service Charge | E Cyclical | F Void | G address | H amount
    $w = @{ A = 9.4; B = 14.5; C = 14.5; D = 8.5; E = 8.5; F = 11; G = 21.5; H = 12.7; AB = 29 }
    foreach ($k in @($w.Keys)) { $p1.Range("${k}1").EntireColumn.ColumnWidth = [double]$w[$k] }

    # Top boxes in F now span E:F
    foreach ($r in 7, 8, 14, 15) {
        Fmt $p1 "F$r" "E$r"
        $p1.Range("E$r").Formula = $p1.Range("F$r").Formula
        $p1.Range("F$r").ClearContents()
        $p1.Range("E${r}:F$r").Merge()
    }

    # Invoice date / no beside PLEASE ISSUE AN ONLINE PAYMENT TO
    $p1.Range("A11:H11").UnMerge(); $p1.Range("A12:H12").UnMerge()
    Fmt $p1 "E7:H7" "E11:H11"; Fmt $p1 "E8:H8" "E12:H12"
    $xl.CutCopyMode = $false
    $p1.Range("A11:D11").Merge(); $p1.Range("A12:D12").Merge()
    $p1.Range("E11:F11").Merge(); $p1.Range("E12:F12").Merge(); $p1.Range("G11:H11").Merge(); $p1.Range("G12:H12").Merge()
    $p1.Range("G11:H12").HorizontalAlignment = -4152
    $p1.Range("E12:H12").NumberFormat = 'General'
    $p1.Range("E12:H12").WrapText = $true
    $p1.Range("E11").Formula = '=IF(OR($AA$1="",$AA$7),"",UPPER(INDEX(tblLabels[Col 2],$AA$3)))'
    $p1.Range("G11").Formula = '=IF(OR($AA$1="",$AA$7),"",UPPER(INDEX(tblLabels[Col 3],$AA$3)))'
    $d = ($(foreach ($r in 19..23) { "IF(AND(AC$r<>`"`",SUMPRODUCT(--(AC`$19:AC$r=AC$r))=1),`", `"&AC$r,`"`")" }) -join '&')
    $f = ($(foreach ($r in 19..23) { "IF(AND(AD$r<>`"`",SUMPRODUCT(--(AD`$19:AD$r=AD$r))=1),`", `"&AD$r,`"`")" }) -join '&')
    $p1.Range("E12").Formula = "=IF(OR(`$AA`$1=`"`",`$AA`$7),`"`",MID($d,3,200))"
    $p1.Range("G12").Formula = "=IF(OR(`$AA`$1=`"`",`$AA`$7),`"`",MID($f,3,200))"

    # Header row of the payment lines
    $p1.Range("D18:F18").UnMerge()
    Fmt $p1 "D18" "B18"; Fmt $p1 "C18" "D18:F18"
    $p1.Range("B18").Formula = '=INDEX(tblLabels[Col 4],$AA$3)'
    $p1.Range("C18").ClearContents(); $p1.Range("B18:C18").Merge()
    $p1.Range("D18").Formula = '=IF($AA$7,INDEX(tblLabels[Col 2],$AA$3),IF(COUNTIF($AE$19:$AE$23,"?*")>0,"Service Charge",""))'
    $p1.Range("E18").Formula = '=IF($AA$7,INDEX(tblLabels[Col 3],$AA$3),IF(COUNTIF($AF$19:$AF$23,"?*")>0,"Cyclical",""))'
    $p1.Range("F18").Formula = '=IF($AA$7,"",IF(COUNTIF($AG$19:$AG$23,"?*")>0,"Void",""))'
    $p1.Range("D18:F18").WrapText = $true

    foreach ($r in 19..23) {
        $sc = "INDEX(tblPay[Service Charge],`$AA$r)"; $cy = "INDEX(tblPay[Cyclical],`$AA$r)"; $vo = "INDEX(tblPay[Void],`$AA$r)"
        $p1.Range("AC$r").Formula = "=IF(`$AA$r=`"`",`"`",IF(INDEX(tblPay[Inv / Meeting Date],`$AA$r)=`"`",`"`",TEXT(INDEX(tblPay[Inv / Meeting Date],`$AA$r),`"dd/mm/yyyy`")))"
        $p1.Range("AD$r").Formula = "=IF(`$AA$r=`"`",`"`",INDEX(tblPay[Inv / Ref No],`$AA$r)&`"`")"
        $p1.Range("AE$r").Formula = "=IF(`$AA$r=`"`",`"`",$(YN $sc))"
        $p1.Range("AF$r").Formula = "=IF(`$AA$r=`"`",`"`",$(YN $cy))"
        $p1.Range("AG$r").Formula = "=IF(`$AA$r=`"`",`"`",$(YN $vo))"
        $cat = "IF(AE$r=`"Yes`",`", Service Charge`",`"`")&IF(AF$r=`"Yes`",`", Cyclical`",`"`")&IF(AG$r=`"Yes`",`", Void`",`"`")"
        $desc = "IF(`$AA$r=`"`",`"`",IF(INDEX(tblPay[Description / Work Type],`$AA$r)=`"`",`"`",INDEX(tblPay[Description / Work Type],`$AA$r)))&IF(`$AA$r=`"`",`"`",IF(INDEX(tblPay[Period],`$AA$r)=`"`",`"`",`" (`"&INDEX(tblPay[Period],`$AA$r)&`")`"))"

        $p1.Range("D${r}:F$r").UnMerge()
        Fmt $p1 "D$r" "B$r"; Fmt $p1 "C$r" "D${r}:F$r"
        $p1.Range("C$r").ClearContents()
        $p1.Range("B$r").Formula = "=$desc&IF(AND(`$AA`$7,$cat<>`"`"),CHAR(10)&`"Category: `"&MID($cat,3,99),`"`")"
        $p1.Range("B${r}:C$r").Merge()
        $p1.Range("B${r}:C$r").WrapText = $true
        $p1.Range("D$r").Formula = "=IF(`$AA$r=`"`",`"`",IF(`$AA`$7,AC$r,AE$r))"
        $p1.Range("E$r").Formula = "=IF(`$AA$r=`"`",`"`",IF(`$AA`$7,AD$r,AF$r))"
        $p1.Range("F$r").Formula = "=IF(OR(`$AA$r=`"`",`$AA`$7),`"`",AG$r)"
        $p1.Range("D${r}:F$r").NumberFormat = 'General'
        $p1.Range("D${r}:F$r").WrapText = $true
        $p1.Range("D${r}:F$r").HorizontalAlignment = -4108
        $p1.Range("AB$r").Formula = "=B$r"
        $p1.Range("AB$r").WrapText = $true
    }
    $xl.CutCopyMode = $false

    # Suggested file name used the invoice number from C19
    $j10 = $p1.Range("J10").Formula
    if ($j10 -notmatch '\$C\$19') { throw "J10 has no C19" }
    $p1.Range("J10").Formula = $j10.Replace('$C$19', '$AD$19')

    $xl.Calculate()
    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "Part 1 form: Inv Date and Inv No shown top right (except Staff Expense / Board Member); Service Charge, Cyclical and Void columns on each line, shown only when filled in.")

    $ok = $xl.Run("AutoSave.SaveNow")
    if (-not $ok) { throw "SaveNow returned False" }
    $wb.Saved = $true
    $wb.Close($false)
    "Done."
}
catch {
    "FAILED: $($_.Exception.Message)"
    if ($wb) { $wb.Close($false) }
}
finally {
    $xl.Quit()
}
