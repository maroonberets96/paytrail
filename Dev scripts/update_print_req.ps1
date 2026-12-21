# One print tab (27/10/2026), run after update_one_pdf.ps1:
#  - Print Part 1 is renamed Print Req. Part 2 moves onto it under Part 1 (rows 48-66, page 2 after a page break),
#    built from Part 1's own header / heading / box rows so both pages match. The Print Part 2 tab is deleted.
#  - The print zoom is worked out in FitLineRows (as wide as the page, smaller only if Part 1 is too tall for one
#    page), because Excel ignores a manual page break with Fit to pages.
#  - Save as PDF / Ctrl+P give both pages. VBA, How to Use and Lists text say Print Req.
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
function SetCode($wb, [string]$module, [scriptblock]$change) {
    $cm = $wb.VBProject.VBComponents.Item($module).CodeModule
    $code = & $change ($cm.Lines(1, $cm.CountOfLines))
    $cm.DeleteLines(1, $cm.CountOfLines); $cm.AddFromString($code.TrimEnd("`r", "`n"))
}

$newExport = @'
' Part 1 and Part 2 in one PDF: Part 1 on page 1, Part 2 (from row 48, after a page break) on page 2.
Public Sub ExportRequisitionToPDF(ByVal target As String)
    exporting = True
    On Error GoTo Failed
    ThisWorkbook.Worksheets("Print Req").ExportAsFixedFormat Type:=xlTypePDF, fileName:=target, _
        Quality:=xlQualityStandard, IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
    exporting = False
    Exit Sub
Failed:
    exporting = False
    Err.Raise Err.Number, , Err.Description
End Sub
'@

$fitZoom = @'

' Print scale for Print Req, so Part 1 (rows 1 to 47) fills page 1 and Part 2 starts page 2.
' Normally Excel fits it to the page width. When Part 1 is too tall for that (long text on several lines),
' a zoom is set instead: Excel would ignore the page break if it were fitted to a number of pages tall.
' Printed columns come out a little wider than on screen, hence 0.93.
Private Sub FitZoom(ByVal ws As Worksheet)
    Dim wFit As Double, hFit As Double, z As Long
    With ws.PageSetup
        wFit = (Application.CentimetersToPoints(21) - .LeftMargin - .RightMargin) / ws.Range("A1:H1").Width
        hFit = 0.97 * (Application.CentimetersToPoints(29.7) - .TopMargin - .BottomMargin) / ws.Range("A1:A" & PART2_ROW - 1).Height
        If hFit >= wFit Then
            If .Zoom <> False Or .FitToPagesWide <> 1 Or .FitToPagesTall <> False Then
                .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
            End If
        Else
            z = Int(100 * Application.WorksheetFunction.Min(hFit, 0.93 * wFit))
            If .Zoom <> z Then .Zoom = z
        End If
    End With
End Sub
'@

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    $wb.Unprotect($pw)
    foreach ($n in 'Audit Log', 'Print Part 1', 'Print Part 2', 'How to Use', 'Lists') { $wb.Worksheets.Item($n).Unprotect($pw) }
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }
    $p1 = $wb.Worksheets.Item("Print Part 1"); $p2 = $wb.Worksheets.Item("Print Part 2")
    if ($xl.WorksheetFunction.CountA($p1.Range("A47:H80")) -ne 0) { throw "Print Part 1 rows 47-80 aren't empty" }
    if ($p2.Range("A11").Value2 -ne "PAYMENT BEING AUTHORISED TO" -or $p1.Range("A35").Value2 -notlike "PAYING OFFICER*" -or $p1.Range("A40").Value2 -ne "SIGNATORIES") { throw "Layout isn't as expected" }

    # ---------- Part 2 under Part 1 ----------
    function CopyRows($from, [int]$src, [int]$dst, [int]$n) {
        $from.Range("A${src}:H$($src + $n - 1)").Copy($p1.Range("A$dst")) | Out-Null
        for ($k = 0; $k -lt $n; $k++) { $p1.Rows.Item($dst + $k).RowHeight = $from.Rows.Item($src + $k).RowHeight }
    }
    CopyRows $p1 1 48 9                 # header and Req No row
    CopyRows $p2 10 57 3                # payee and total amount (no bank details)
    $p1.Rows.Item(60).RowHeight = 16
    CopyRows $p1 40 61 1                # section heading
    $p1.Rows.Item(62).RowHeight = 6
    CopyRows $p1 35 63 4                # signature box
    $p1.Range("F50").Value2 = "Part 2"
    $p1.Range("F51").Value2 = "Before Bankline authorisation"
    $p1.Range("A55").Validation.Delete()
    $p1.Range("A55").Formula = '=$A$8'; $p1.Range("A55").MergeArea.Locked = $true
    $p1.Range("A59").Formula = '=$A$12'
    $p1.Range("G59").Formula = '=$G$25'
    $p1.Range("A61").Value2 = "2ND VERIFICATION"
    $p1.Range("A63").Value2 = "2ND VERIFIED & AUTHORISING OFFICER"
    $p1.Range("A64").Value2 = "Before BANKLINE authorisation the amount should be checked against the requisition, invoice and Bankline sheet when this is signed by the 2nd Verifying Officer."
    if ($p1.Range("A65").Value2 -ne "SIGNATURE" -or $p1.Range("F65").Value2 -ne "DATE") { throw "Signature row didn't copy as expected" }
    # the logo and the two signature lines come across with the rows; name the lines like the others
    if (@($p1.Shapes | Where-Object { $_.Type -eq 13 -and $_.TopLeftCell.Row -ge 48 }).Count -ne 1) { throw "Expected one logo on Part 2" }
    $lines = @($p1.Shapes | Where-Object { $_.Type -eq 9 -and $_.TopLeftCell.Row -ge 48 } | Sort-Object Left)
    if ($lines.Count -ne 2) { throw "Expected two signature lines on Part 2, found $($lines.Count)" }
    $lines[0].Name = "SignLine11"; $lines[1].Name = "SignLine12"

    $ps = $p1.PageSetup
    $ps.PrintArea = '$A$1:$H$66'
    $ps.LeftFooter = $ps.LeftFooter.Replace("  |  Part 1", "")
    $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = $false
    $p1.ResetAllPageBreaks()
    $p1.HPageBreaks.Add($p1.Range("A48")) | Out-Null

    # ---------- VBA ----------
    SetCode $wb "Module1" {
        param($code)
        if ($code -match 'FitZoom') { throw "Already added" }
        $code = Swap $code ("    SetFooter ThisWorkbook.Worksheets(`"Print Part 2`"), rev, fp`r`n") ""
        $m = [regex]::Matches($code, "(?s)' Part 1 and Part 2 in one PDF:.*?Public Sub ExportRequisitionToPDF\(.*?\r\nEnd Sub\r\n")
        if ($m.Count -ne 1) { throw "ExportRequisitionToPDF not found once" }
        $code = $code.Remove($m[0].Index, $m[0].Length).Insert($m[0].Index, (Crlf $newExport).TrimEnd("`r", "`n") + "`r`n")
        $code = Swap $code "' Ctrl+P on Print Part 1 / Print Part 2." "' Ctrl+P on Print Req (both pages)."
        $code = Swap $code "Private exporting As Boolean" "Private Const PART2_ROW As Long = 48     ' Print Req: Part 2 starts here, on page 2`r`nPrivate exporting As Boolean"
        $code = Swap $code (Crlf @'
            ws.rows(r).RowHeight = Application.WorksheetFunction.Max(26, ws.rows(r).RowHeight + 6)
        End If
    Next r
End Sub
'@) (Crlf @'
            ws.rows(r).RowHeight = Application.WorksheetFunction.Max(26, ws.rows(r).RowHeight + 6)
        End If
    Next r
    FitZoom ws
End Sub
'@)
        $code = $code.TrimEnd("`r", "`n") + "`r`n" + (Crlf $fitZoom).TrimEnd("`r", "`n")
        $code.Replace('"Print Part 1"', '"Print Req"').Replace("Print Part 1", "Print Req")
    }
    SetCode $wb "ThisWorkbook" { param($code) (Swap $code 'Case "Print Part 1", "Print Part 2"' 'Case "Print Req"').Replace('"Print Part 1"', '"Print Req"') }
    SetCode $wb "Security" { param($code) Swap $code '"Print Part 1", "Print Part 2", ' '"Print Req", ' }
    SetCode $wb "Changes" { param($code) Swap $code "(Print Part 1 > Save as PDF)" "(Print Req > Save as PDF)" }
    foreach ($c in $wb.VBProject.VBComponents) { $cm = $c.CodeModule; if ($cm.CountOfLines -gt 0 -and $cm.Lines(1, $cm.CountOfLines) -match 'Print Part') { throw "$($c.Name) still mentions Print Part" } }

    # ---------- tabs ----------
    $xl.DisplayAlerts = $false
    $p2.Visible = -1; $p2.Delete()
    $p1.Name = "Print Req"
    $xl.Run("Module1.FitLineRows")                       # compiles Module1 and sets the zoom
    if ($p1.Rows.Item(48).PageBreak -ne -4135) { throw "No manual page break at row 48" }

    # ---------- help text ----------
    $tr = $p1.Shapes.Item("txtHowTo").TextFrame2.TextRange
    if (-not $tr.Text.Contains("Part 2 (Bankline) on page 2.")) { throw "Print Req help text not found" }
    $tr.Replace("Part 2 (Bankline) on page 2.", "Part 2 (Bankline, further down this tab) on page 2.") | Out-Null
    $h = $wb.Worksheets.Item("How to Use")
    if ($h.Range("B10").Value2 -ne "Print Part 2" -or $h.Range("B9").Value2 -ne "Print Part 1") { throw "How to Use rows 9/10 aren't as expected" }
    $h.Range("B9").Value2 = "Print Req"
    $h.Range("C9").Value2 = "The requisition form: Part 1 at the top, Part 2 (2nd verification before Bankline, no bank details) underneath. Pick a Req No in the orange box and it fills itself in. Save as PDF makes one PDF (Part 1 on page 1, Part 2 on page 2) and locks the requisition."
    $h.Rows(10).Delete() | Out-Null
    $h.Rows(9).AutoFit() | Out-Null
    foreach ($ws in $h, $wb.Worksheets.Item("Lists")) { $ws.UsedRange.Replace("Print Part 1", "Print Req", 2) | Out-Null }

    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Req", "", "", "", "", "", "One print tab: Print Part 1 renamed Print Req with Part 2 underneath (page 2); Print Part 2 tab removed.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
