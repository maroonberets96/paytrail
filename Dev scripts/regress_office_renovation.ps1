# Regression tests for the Office Renovation change. old = register before, new = after. Both opened read-only.
param([string]$pw, [string]$old, [string]$new)
$ErrorActionPreference = 'Stop'
$results = New-Object System.Collections.ArrayList
function T($name, [bool]$ok, $detail = '') { [void]$results.Add([pscustomobject]@{ Test = $name; Result = $(if ($ok) { 'PASS' } else { 'FAIL' }); Detail = $detail }) }
function Chain($x) { try { [string]$x.Run("'new.xlsm'!AuditLog.CheckLogChain") } catch { "" } }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1

function OpenBook($path) {
    $wb = $xl.Workbooks.Open($path, 0, $true); $xl.EnableEvents = $false
    $wb.Unprotect($pw); foreach ($ws in $wb.Worksheets) { $ws.Unprotect($pw) }
    $p = $wb.Worksheets.Item("Print Req"); $p.Visible = -1
    $wb
}
function Snapshot($wb, $req) {
    $p = $wb.Worksheets.Item("Print Req")
    $p.Range("A8").Value2 = $req; $xl.Calculate(); [void]$xl.Run("'" + $wb.Name + "'!Module1.FitLineRows"); $xl.Calculate()
    $sb = New-Object System.Text.StringBuilder
    foreach ($r in 1..66) {
        [void]$sb.Append("R$r h=" + $p.Rows.Item($r).RowHeight + " hid=" + $p.Rows.Item($r).Hidden + ":")
        foreach ($c in 1..8) { $cell = $p.Cells($r, $c); [void]$sb.Append($cell.Text + "[" + $cell.MergeArea.Address($false, $false) + "]|") }
        [void]$sb.Append("`n")
    }
    [void]$sb.Append("zoom=" + $p.PageSetup.Zoom + " pages=" + $p.PageSetup.Pages.Count)
    $sb.ToString()
}
function ReqList($wb) {
    $ids = $wb.Worksheets.Item("Payments").ListObjects.Item("tblPay").ListColumns.Item("Req No").DataBodyRange.Value2
    $s = New-Object System.Collections.Generic.List[string]
    for ($i = 1; $i -le $ids.GetLength(0); $i++) { $v = [string]$ids[$i, 1]; if ($v -like 'REQ-*' -and -not $s.Contains($v)) { $s.Add($v) } }
    $s
}
function ColVals($wb, $name) { ,$wb.Worksheets.Item("Payments").ListObjects.Item("tblPay").ListColumns.Item($name).DataBodyRange.Value2 }

try {
    # 12. Protection as saved (checked on a fresh read-only open before anything is unprotected)
    $wq = $xl.Workbooks.Open($new, 0, $true); $xl.EnableEvents = $false
    $unprot = @($wq.Worksheets | Where-Object { -not $_.ProtectContents } | ForEach-Object { $_.Name })
    T "Protection: every sheet protected in the saved file" ($unprot.Count -eq 0) ($unprot -join ', ')
    T "Protection: workbook structure protected" ([bool]$wq.ProtectStructure)
    $vis = @($wq.Worksheets | Where-Object { $_.Visible -eq -1 } | ForEach-Object { $_.Name })
    T "Saved with only the Start tab visible (as SaveNow does)" (($vis -join ',') -eq 'Start') ($vis -join ', ')
    $pq = $wq.Worksheets.Item("Print Req")
    T "Print Req helper column AI hidden" ([bool]$pq.Columns.Item("AI").Hidden)
    $wq.Close($false)
    $wo = OpenBook $old; $wn = OpenBook $new
    $reqs = ReqList $wn
    $loN = $wn.Worksheets.Item("Payments").ListObjects.Item("tblPay")
    $loO = $wo.Worksheets.Item("Payments").ListObjects.Item("tblPay")

    # 1. Structure
    $hn = @($loN.HeaderRowRange.Value2); $ho = @($loO.HeaderRowRange.Value2)
    $exp = [System.Collections.ArrayList]@($ho); $exp.Insert([array]::IndexOf($ho, 'Void') + 1, 'Office Renovation')
    T "Payments: Office Renovation column sits after Void, other columns unchanged" (($hn -join '|') -eq ($exp -join '|'))
    T "Payments: same number of rows as before" ($loN.ListRows.Count -eq $loO.ListRows.Count) "$($loN.ListRows.Count) rows"
    $orR = $loN.ListColumns.Item("Office Renovation").DataBodyRange
    $vf = try { $orR.Validation.Formula1 } catch { 'mixed' }
    T "Payments: Y/N drop-down on every row of the new column" ($vf -eq '=YNList') $vf
    T "Payments: new column starts empty" ($xl.WorksheetFunction.CountA($orR) -eq 0)

    # 2. Existing data and checks unchanged
    $same = $true; $bad = ''
    foreach ($c in $ho) {
        $a = ColVals $wo $c; $b = ColVals $wn $c
        for ($i = 1; $i -le $a.GetLength(0); $i++) { if ("$($a[$i,1])" -ne "$($b[$i,1])") { $same = $false; $bad = "$c row $i"; break } }
        if (-not $same) { break }
    }
    T "Payments: every existing value, incl. Check / Flags / Lock, identical to before" $same $bad

    # 3. Integrity
    T "Audit Log chain intact" ((Chain $xl) -eq '')
    T "Imported history check matches" ([bool]$xl.Run("'new.xlsm'!ReqLocks.HistoryMatches"))
    $rl = $wn.Worksheets.Item("Req Locks"); $last = $rl.Cells($rl.Rows.Count, 1).End(-4162).Row
    $latest = @{}; for ($r = 6; $r -le $last; $r++) { $q = $rl.Range("A$r").Text; if ($q -like 'REQ-*') { $latest[$q] = $r } }
    $lockedReqs = @($latest.Keys | Where-Object { $rl.Range("C$($latest[$_])").Text -eq 'Locked' })
    $bad = @($lockedReqs | Where-Object { $xl.Run("'new.xlsm'!ReqLocks.Fingerprint", $_) -ne $rl.Range("G$($latest[$_])").Text })
    T "Every locked Req still matches its lock ($($lockedReqs.Count) locked)" ($bad.Count -eq 0) ($bad -join ', ')

    # 4. Cell protection follows Void on every row
    $vR = $loN.ListColumns.Item("Void").DataBodyRange
    $diff = 0; for ($i = 1; $i -le $orR.Rows.Count; $i++) { if ($orR.Cells($i, 1).Locked -ne $vR.Cells($i, 1).Locked) { $diff++ } }
    T "Office Renovation editable/locked exactly where Void is" ($diff -eq 0) "$diff rows differ"

    # 5. Print Req identical to before for every Req when the column is blank
    $diffs = @()
    $shrunk = @(); $grown = @(); $wide = @()
    foreach ($q in $reqs) {
        $sa = (Snapshot $wo $q) -replace ' h=[\d\.]+', ''; $hA = @(1..66 | ForEach-Object { $wo.Worksheets.Item("Print Req").Rows.Item($_).RowHeight })
        $sb2 = (Snapshot $wn $q) -replace ' h=[\d\.]+', ''; $hB = @(1..66 | ForEach-Object { $wn.Worksheets.Item("Print Req").Rows.Item($_).RowHeight })
        if (($sa -replace 'zoom=\S+', '') -ne ($sb2 -replace 'zoom=\S+', '')) { $diffs += $q }
        for ($i = 0; $i -lt 66; $i++) { if ($hB[$i] -lt $hA[$i]) { $shrunk += "$q row $($i+1)" } elseif ($hB[$i] -gt $hA[$i]) { $grown += "$q row $($i+1) $($hA[$i])->$($hB[$i])" } }
        $pn = $wn.Worksheets.Item("Print Req"); $w1 = $pn.Range("B19").MergeArea.Width; $w2 = $pn.Range("AB19").Width
        if ([math]::Abs(($w1 - 5.5) - $w2) -gt 3) { $wide += "$q B=$w1 AB=$w2" }
    }
    T "Print Req: same text, columns and merges as before for all $($reqs.Count) Reqs (column blank)" ($diffs.Count -eq 0) ($diffs -join ', ')
    T "Print Req: no line got shorter than before" ($shrunk.Count -eq 0) (($shrunk | Select-Object -First 5) -join '; ')
    T "Line-height fix: hidden helper matches the printed description width on every Req" ($wide.Count -eq 0) (($wide | Select-Object -First 5) -join '; ')
    T "Line-height fix: lines that are now taller (info)" $true $(if ($grown) { $grown -join '; ' } else { 'none' })

    # 6. Y / y / ' Y ' show; N / blank / other don't; per line
    $keys = ColVals $wn "Key"
    function RowsOf($q) { $o = @(); for ($i = 1; $i -le $keys.GetLength(0); $i++) { if ("$($keys[$i,1])" -like "$q|*") { $o += $i } }; $o }
    $p = $wn.Worksheets.Item("Print Req")
    $multi = $reqs | Where-Object { @(RowsOf $_).Count -ge 2 } | Select-Object -First 1
    if ($multi) {
        $rows = @(RowsOf $multi); $vals = @('Y', 'N', 'y', ' Y ', 'X')
        for ($k = 0; $k -lt $rows.Count; $k++) { $orR.Cells($rows[$k], 1).Value2 = $vals[$k % 5] }
        $p.Range("A8").Value2 = $multi; $xl.Calculate(); [void]$xl.Run("'new.xlsm'!Module1.FitLineRows")
        $ok = $true; $det = @()
        for ($k = 0; $k -lt $rows.Count; $k++) {
            $want = $vals[$k % 5].Trim().ToUpper() -eq 'Y'; $t = $p.Range("B$(19 + $k)").Text
            $has = $t.EndsWith("`nOffice Renovation"); if ($has -ne $want) { $ok = $false }; $det += "'$($vals[$k % 5])'=" + $(if ($has) { 'shown' } else { 'not shown' })
        }
        T "Shows only on lines marked Y (any case / spaces) - $multi" $ok ($det -join '; ')
        foreach ($r in $rows) { $orR.Cells($r, 1).Value2 = '' }
    } else { T "Mixed-line test" $false "no Req with 3+ lines" }

    # 7. Every Req, every line Y: label on each line, Part 1 still one page, rows tall enough
    $fails = @()
    foreach ($q in $reqs) {
        $rows = @(RowsOf $q); foreach ($r in $rows) { $orR.Cells($r, 1).Value2 = 'Y' }
        $p.Range("A8").Value2 = $q; $xl.Calculate(); [void]$xl.Run("'new.xlsm'!Module1.FitLineRows"); $xl.Calculate()
        $n = [math]::Min($rows.Count, 5)
        for ($k = 0; $k -lt $n; $k++) {
            $r = 19 + $k; $t = $p.Range("B$r").Text
            if (-not $t.EndsWith("`nOffice Renovation")) { $fails += "$q line $($k+1) no label" }
            if ($p.Rows.Item($r).Hidden) { $fails += "$q line $($k+1) hidden" }
            $lines = ($t -split "`n").Count
            if ($p.Rows.Item($r).RowHeight -lt (12 * $lines)) { $fails += "$q line $($k+1) too short ($($p.Rows.Item($r).RowHeight)pt for $lines lines)" }
        }
        if ($p.PageSetup.Pages.Count -ne 2) { $fails += "$q pages=$($p.PageSetup.Pages.Count)" }
        if ($p.Range("A48").Text -ne $wo.Worksheets.Item("Print Req").Range("A48").Text) { $fails += "$q Part 2 moved" }
        foreach ($r in $rows) { $orR.Cells($r, 1).Value2 = '' }
    }
    T "All $($reqs.Count) Reqs with every line Y: label on every line, rows fit, still 2 pages" ($fails.Count -eq 0) (($fails | Select-Object -First 8) -join '; ')

    # 8. Lock fingerprint: blank = unchanged, filled = tamper detected
    if ($lockedReqs.Count) {
        $q = $lockedReqs[0]; $r1 = (RowsOf $q)[0]; $fp0 = $xl.Run("'new.xlsm'!ReqLocks.Fingerprint", $q)
        $orR.Cells($r1, 1).Value2 = 'Y'; $fpY = $xl.Run("'new.xlsm'!ReqLocks.Fingerprint", $q)
        $orR.Cells($r1, 1).Value2 = 'N'; $fpN = $xl.Run("'new.xlsm'!ReqLocks.Fingerprint", $q)
        $orR.Cells($r1, 1).Value2 = '';  $fpB = $xl.Run("'new.xlsm'!ReqLocks.Fingerprint", $q)
        T "Lock: setting Office Renovation on a locked Req is detected as a change ($q)" (($fpY -ne $fp0) -and ($fpN -ne $fp0) -and ($fpY -ne $fpN))
        T "Lock: clearing it again matches the original lock" ($fpB -eq $fp0)
    }

    # 9. Imported history covers the new column
    $reqNos = ColVals $wn "Req No"; $oldRow = 0; for ($i = 1; $i -le $reqNos.GetLength(0); $i++) { if ("$($reqNos[$i,1])" -like 'OLD-*') { $oldRow = $i; break } }
    $orR.Cells($oldRow, 1).Value2 = 'Y'
    T "History check flags Office Renovation typed on an imported OLD- row" (-not [bool]$xl.Run("'new.xlsm'!ReqLocks.HistoryMatches"))
    $orR.Cells($oldRow, 1).Value2 = ''
    T "History check matches again once cleared" ([bool]$xl.Run("'new.xlsm'!ReqLocks.HistoryMatches"))

    # 10. New row in the table gets the drop-down
    $lr = $loN.ListRows.Add(); $c = $lr.Range.Cells(1, $loN.ListColumns.Item("Office Renovation").Index)
    $f = try { $c.Validation.Formula1 } catch { '' }
    T "A new line added to the table gets the Y/N drop-down" ($f -eq '=YNList') $f
    $lr.Delete()

    # 11. Staff Expense: Category line and Office Renovation together
    $staff = $reqs | Where-Object { $loN.ListColumns.Item("Request Type").DataBodyRange.Cells((RowsOf $_)[0], 1).Text -eq 'Staff Expense' } | Select-Object -First 1
    if ($staff) {
        $r1 = (RowsOf $staff)[0]; $sc = $loN.ListColumns.Item("Service Charge").DataBodyRange.Cells($r1, 1); $scOld = $sc.Value2
        $sc.Value2 = 'Y'; $orR.Cells($r1, 1).Value2 = 'Y'
        $p.Range("A8").Value2 = $staff; $xl.Calculate(); [void]$xl.Run("'new.xlsm'!Module1.FitLineRows")
        $t = $p.Range("B19").Text
        T "Staff Expense: 'Category: Service Charge' then 'Office Renovation' ($staff)" ($t -match "Category: Service Charge`nOffice Renovation$") ($t -replace "`n", ' / ')
        $sc.Value2 = $scOld; $orR.Cells($r1, 1).Value2 = ''
    }

    # ---- Other kinds of test ----

    # 13. No formula errors on Print Req or in Check / Flags, any Req, with and without Y
    $errs = @()
    foreach ($q in $reqs) {
        foreach ($mode in '', 'Y') {
            $rows = @(RowsOf $q); foreach ($r in $rows) { $orR.Cells($r, 1).Value2 = $mode }
            $p.Range("A8").Value2 = $q; $xl.Calculate(); [void]$xl.Run("'new.xlsm'!Module1.FitLineRows"); $xl.Calculate()
            $v = $p.Range("A1:AM66").Value2
            foreach ($x in $v) { if ($x -is [int]) { $errs += "$q ($mode) Print Req error $x"; break } }
            foreach ($r in $rows) { foreach ($cn in 'Check', 'Flags') { $t = $loN.ListColumns.Item($cn).DataBodyRange.Cells($r, 1).Text; if ($t -like '#*') { $errs += "$q $cn $t" } } }
            foreach ($r in $rows) { $orR.Cells($r, 1).Value2 = '' }
        }
    }
    T "No #REF!/#VALUE!/#N/A on Print Req or in Check / Flags (all Reqs, blank and Y)" ($errs.Count -eq 0) (($errs | Select-Object -First 5) -join '; ')

    # 14. Each request type in the register: Y changes only the description and row height of that line
    $types = @{}
    foreach ($q in $reqs) { $t = $loN.ListColumns.Item("Request Type").DataBodyRange.Cells(@(RowsOf $q)[0], 1).Text; if (-not $types.ContainsKey($t)) { $types[$t] = $q } }
    foreach ($t in $types.Keys) {
        $q = $types[$t]; $r1 = @(RowsOf $q)[0]
        $a = (Snapshot $wn $q) -split "`n(?=R\d+ h=|zoom=)"; $orR.Cells($r1, 1).Value2 = 'Y'; $b = (Snapshot $wn $q) -split "`n(?=R\d+ h=|zoom=)"; $orR.Cells($r1, 1).Value2 = ''
        $changed = @(); for ($i = 0; $i -lt $a.Count; $i++) { if ($a[$i] -ne $b[$i]) { $changed += $i + 1 } }
        $okLine = ($b[18] -match 'Office Renovation') -and ($changed.Count -eq 1) -and ($changed[0] -eq 19 -or $changed[0] -eq 67)
        if ($changed.Count -eq 2 -and $changed[0] -eq 19 -and $changed[1] -eq 67) { $okLine = $b[18] -match 'Office Renovation' }
        T "Type '$t' ($q): Y adds the label to line 1 only, nothing else on the form moves" $okLine ("rows changed: " + ($changed -join ','))
    }

    # 15. Five-line Req built for the test: Y / y / ' Y ' / N / X, and worst-case text with every line Y
    $q = $multi; $first = @(RowsOf $q)[0]
    while (@(RowsOf $q).Count -lt 5) {
        $loN.ListRows.Add($first + 1) | Out-Null
        $loN.DataBodyRange.Cells($first + 1, $loN.ListColumns.Item("Req No").Index).Value2 = $q
        $xl.Calculate(); $keys = ColVals $wn "Key"
    }
    $rows = @(RowsOf $q) | Sort-Object { [int](("$($keys[$_,1])" -split '\|')[1]) }
    $vals = @('Y', 'y', ' Y ', 'N', 'X')
    for ($k = 0; $k -lt 5; $k++) { $orR.Cells($rows[$k], 1).Value2 = $vals[$k]; $loN.ListColumns.Item("Amount").DataBodyRange.Cells($rows[$k], 1).Value2 = [double](100 + $k) }
    $p.Range("A8").Value2 = $q; $xl.Calculate(); [void]$xl.Run("'new.xlsm'!Module1.FitLineRows")
    $det = @(); $ok = $true
    for ($k = 0; $k -lt 5; $k++) { $has = $p.Range("B$(19 + $k)").Text.EndsWith("`nOffice Renovation"); $want = $k -lt 3; if ($has -ne $want) { $ok = $false }; $det += "'$($vals[$k])'=" + $(if ($has) { 'shown' } else { 'not shown' }) }
    T "5-line Req: Y, y and ' Y ' show; N and other values don't" $ok ($det -join '; ')
    T "5-line Req: total still adds up (510.00)" ($p.Range("G25").Value2 -eq 510) $p.Range("G25").Text
    $long = 'Strip out and full refurbishment of the ground floor office including new partitions, suspended ceiling, LED lighting, power and data, decoration and new floor coverings throughout'
    for ($k = 0; $k -lt 5; $k++) { $orR.Cells($rows[$k], 1).Value2 = 'Y'; $loN.ListColumns.Item("Description / Work Type").DataBodyRange.Cells($rows[$k], 1).Value2 = $long; $loN.ListColumns.Item("Address / Property").DataBodyRange.Cells($rows[$k], 1).Value2 = 'Oakridge Housing Head Office, 1st and Ground Floor, 12 High Street, Sampletown AB1 2CD' }
    $p.Range("A8").Value2 = $q; $xl.Calculate(); [void]$xl.Run("'new.xlsm'!Module1.FitLineRows"); $xl.Calculate()
    $hb = @($p.HPageBreaks | ForEach-Object { $_.Location.Row })
    T "Worst case (5 long lines, all Y): still 2 pages, Part 2 starts on page 2" (($p.PageSetup.Pages.Count -eq 2) -and ($hb -contains 48)) ("pages=" + $p.PageSetup.Pages.Count + " breaks=" + ($hb -join ',') + " zoom=" + $p.PageSetup.Zoom)
    $short = @(); for ($k = 0; $k -lt 5; $k++) { $r = 19 + $k; $n = ($p.Range("AB$r").Text -split "`n").Count; if ($p.Rows.Item($r).RowHeight -lt 12) { $short += $r } }
    T "Worst case: every line row visible and autofitted" ($short.Count -eq 0) ($short -join ',')
    $p.ExportAsFixedFormat(0, (Join-Path (Split-Path $new) 'worst_case.pdf'))
}
catch { T "Script error at line $($_.InvocationInfo.ScriptLineNumber)" $false $_.Exception.Message }
finally { foreach ($w in @($wo, $wn)) { if ($w) { $w.Close($false) } }; $xl.Quit() }
$results | Format-Table -AutoSize -Wrap | Out-String -Width 250








