# One PDF instead of two (27/10/2026):
#  - Save as PDF on Print Part 1 makes one PDF: page 1 = Print Part 1, page 2 = Print Part 2.
#    Signing order in your e-signature platform: Part 1 first, then Part 2 (2nd verification before Bankline).
#  - Part 2's own Save as PDF button and SavePart2AsPDF are removed (so is the status step to 04 it set).
#  - Part 2 page: no bank details (sort code / account no rows removed); payee and total amount side by side.
#    Fixes Part 2 date prepared (showed 00/01/1900) and total (showed £0.00): they pointed at Part 1 cells
#    that moved on 22/10 (E8, G25).
#  - Ctrl+P on Print Part 2 no longer needs the Part 1 Signed date.
#  - File name ends " - Part 1 and 2"; help text on both print tabs and How to Use updated.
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
function SwapText($shape, [string]$old, [string]$new) {
    $tr = $shape.TextFrame2.TextRange
    if (-not $tr.Text.Contains($old)) { throw "Text not found in $($shape.Name): $old" }
    $tr.Replace($old, $new) | Out-Null
}
# Grows a help panel to fit its text and moves the shapes under it down by the same amount
function FitPanel($ws, [string]$name, [string[]]$below) {
    $sh = $ws.Shapes.Item($name); $h0 = $sh.Height
    $sh.TextFrame2.AutoSize = 1; $d = $sh.Height - $h0; $sh.TextFrame2.AutoSize = 0
    if ($d -le 0) { $sh.Height = $h0; return }
    foreach ($b in $below) { $ws.Shapes.Item($b).Top += $d }
}

$newExport = @'
' Part 1 and Part 2 in one PDF: page 1 is Print Part 1, page 2 is Print Part 2, each with its own page setup.
' Excel only puts several tabs in one PDF when they are grouped, so both are selected for the export.
Public Sub ExportRequisitionToPDF(ByVal target As String)
    Dim upd As Boolean, errNo As Long, errDesc As String
    upd = Application.ScreenUpdating
    Application.ScreenUpdating = False
    exporting = True
    On Error Resume Next
    ThisWorkbook.Activate
    ThisWorkbook.Worksheets(Array("Print Part 1", "Print Part 2")).Select
    If Err.Number = 0 Then
        ThisWorkbook.ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, fileName:=target, _
            Quality:=xlQualityStandard, IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
    End If
    errNo = Err.Number: errDesc = Err.Description
    ThisWorkbook.Worksheets("Print Part 1").Select
    On Error GoTo 0
    exporting = False
    Application.ScreenUpdating = upd
    If errNo <> 0 Then Err.Raise errNo, , errDesc
End Sub
'@

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    $wb.Unprotect($pw)
    foreach ($n in 'Audit Log', 'Print Part 1', 'Print Part 2', 'How to Use') { $wb.Worksheets.Item($n).Unprotect($pw) }
    if ((Chain $xl) -ne '') { throw "Audit Log not intact before starting" }

    # ---------- VBA ----------
    $cm = $wb.VBProject.VBComponents.Item("Module1").CodeModule
    $code = $cm.Lines(1, $cm.CountOfLines)
    if ($code -match 'ExportRequisitionToPDF') { throw "Already added" }

    $code = Swap $code (Crlf @'
' Buttons on Print Part 1 / Print Part 2. The file name comes from the
' "Suggested file name" cell on each sheet, e.g.
' REQ-2026-0001 - ABC Plumbing - Part 1.pdf
'@) (Crlf @'
' Save as PDF button on Print Part 1. It makes one PDF: page 1 is Part 1, page 2 is Part 2
' (2nd verification before Bankline). Part 1 is signed first, then Part 2. The file name comes
' from the "Suggested file name" cell, e.g. REQ-2026-0001 - ABC Plumbing - Part 1 and 2.pdf
'@)

    $code = Swap $code (Crlf @'
    SetFooter ws, rev, fp
    On Error GoTo Failed
    FitLineRows
    ExportSheetToPDF ws.Name, target
    On Error GoTo 0
    AuditLog.WriteLog IIf(reprint, "Part 1 PDF saved again", "Part 1 PDF saved"), "Print Part 1", , reqNo, , , "Rev " & rev, target
'@) (Crlf @'
    SetFooter ws, rev, fp
    SetFooter ThisWorkbook.Worksheets("Print Part 2"), rev, fp
    On Error GoTo Failed
    FitLineRows
    ExportRequisitionToPDF target
    On Error GoTo 0
    AuditLog.WriteLog IIf(reprint, "Part 1 and 2 PDF saved again", "Part 1 and 2 PDF saved"), "Print Part 1", , reqNo, , , "Rev " & rev, target
'@)

    # SavePart2AsPDF goes: Part 2 is now page 2 of the Part 1 PDF
    $m = [regex]::Matches($code, '(?s)Public Sub SavePart2AsPDF\(\).*?\r\nEnd Sub\r\n\r\n')
    if ($m.Count -ne 1) { throw "SavePart2AsPDF not found once" }
    $code = $code.Remove($m[0].Index, $m[0].Length)

    $m = [regex]::Matches($code, '(?s)Public Sub ExportSheetToPDF\(.*?\r\nEnd Sub\r\n')
    if ($m.Count -ne 1) { throw "ExportSheetToPDF not found once" }
    $code = $code.Remove($m[0].Index, $m[0].Length).Insert($m[0].Index, (Crlf $newExport).TrimEnd("`r", "`n") + "`r`n")

    $code = Swap $code (Crlf @'
    ElseIf sheetName = "Print Part 2" And IsEmpty(ReqLocks.PayValue(rows(1), "Part 1 Signed")) Then
        why = "Enter the Part 1 Signed date on the Payments tab first."
'@) ""
    if ($code -match 'SavePart2AsPDF|ExportSheetToPDF') { throw "Something still calls SavePart2AsPDF / ExportSheetToPDF" }

    $cm.DeleteLines(1, $cm.CountOfLines); $cm.AddFromString($code.TrimEnd("`r", "`n"))
    $xl.Run("Module1.FitLineRows")                       # compiles Module1; fails here if it has an error

    # ---------- Print Part 1 ----------
    $p1 = $wb.Worksheets.Item("Print Part 1")
    $f = $p1.Range("J10").Formula
    if (-not $f.EndsWith('&" - Part 1")')) { throw "J10 isn't as expected: $f" }
    $p1.Range("J10").Formula = $f.Substring(0, $f.Length - 2) + ' and 2")'
    SwapText $p1.Shapes.Item("txtHowTo") "4. Click Save as PDF below. The first time" "4. Click Save as PDF below. It makes one PDF: Part 1 on page 1, Part 2 (Bankline) on page 2. The first time"
    SwapText $p1.Shapes.Item("txtHowTo") "place the signature / date fields on the lines." "place the signature / date fields on the lines. Part 1 is signed first, then Part 2."
    FitPanel $p1 "txtHowTo" @("btnSaveAsPDF", "txtStatus", "txtWarnings")

    # ---------- Print Part 2 ----------
    $p2 = $wb.Worksheets.Item("Print Part 2")
    if ($p2.Range("A14").Value2 -ne "SORT CODE" -or $p2.Range("G14").Value2 -ne "TOTAL AMOUNT") { throw "Print Part 2 rows 14/15 aren't as expected" }
    $p2.Range("F8").Formula = "='Print Part 1'!E8"
    $p2.Range("F8").NumberFormat = "dd/mm/yyyy"
    # Payee (A:E) and total amount (G:H) side by side on rows 11/12; bank details rows go
    $xl.DisplayAlerts = $false
    $p2.Range("A11:H12").UnMerge()
    $p2.Range("G14:H15").Copy($p2.Range("G11")) | Out-Null
    $p2.Range("A11:E11").Merge(); $p2.Range("A12:E12").Merge(); $p2.Range("F12").Borders.Item(9).LineStyle = $p2.Range("A12").Borders.Item(9).LineStyle
    $p2.Range("F12").Borders.Item(9).Color = $p2.Range("A12").Borders.Item(9).Color; $p2.Range("F12").Borders.Item(9).Weight = $p2.Range("A12").Borders.Item(9).Weight
    $p2.Range("A12").Formula = "='Print Part 1'!A12"
    $p2.Range("A12").ShrinkToFit = $true
    $p2.Range("G12").Formula = "='Print Part 1'!G25"
    $p2.Range("G12:H12").VerticalAlignment = $p2.Range("A12").VerticalAlignment
    $p2.Rows("13:15").Delete() | Out-Null
    if ($p2.Range("A15").Value2 -ne "2ND VERIFICATION") { throw "Rows didn't line up after removing the bank details" }
    $p2.PageSetup.LeftMargin = $p1.PageSetup.LeftMargin; $p2.PageSetup.RightMargin = $p1.PageSetup.RightMargin
    $p2.Range("J7").Formula = "='Print Part 1'!J10"
    $p2.Shapes.Item("btnSaveAsPDF").Delete()
    $p2.Shapes.Item("txtStatus").Delete()
    SwapText $p2.Shapes.Item("txtHowTo") "1. Once Part 1 is signed in your e-signature platform and the Part 1 Signed date is on the Payments tab, click Save as PDF below.`n2. Combine it with the signed Part 1 and the Bankline sheet, and send it for Bankline authorisation.`nOnce Part 1 is locked, anyone can save or print (Ctrl+P) a copy, signed in or not." `
        "It is page 2 of the PDF made by Save as PDF on Print Part 1, so there is nothing to save here.`nIn your e-signature platform, Part 1 is signed first. The 2nd Verified & Authorising Officer then signs this page before Bankline authorisation."

    # ---------- How to Use ----------
    $h = $wb.Worksheets.Item("How to Use")
    function SetHelp($r, $label, $old, $new) {
        if ($h.Cells.Item($r, 2).Value2 -ne $label) { throw "How to Use row $r isn't '$label'" }
        $t = [string]$h.Cells.Item($r, 3).Value2
        if (-not $t.Contains($old)) { throw "How to Use row ${r}: text not found" }
        $h.Cells.Item($r, 3).Value2 = $t.Replace($old, $new)
    }
    SetHelp 9 "Print Part 1" "Save as PDF locks the requisition." "Save as PDF makes one PDF (Part 1 on page 1, Part 2 on page 2) and locks the requisition."
    SetHelp 10 "Print Part 2" "Follows the same Req No." "Follows the same Req No and prints as page 2 of the Part 1 PDF. No bank details."
    SetHelp 18 "3. Create the PDF" "This locks the requisition." "This locks the requisition and makes one PDF: Part 1 on page 1, Part 2 on page 2."
    SetHelp 19 "4. Send Part 1" "Upload to your e-signature platform." "Upload the PDF to your e-signature platform. Part 1 is signed first, then the 2nd Verified & Authorising Officer signs Part 2."
    $h.Cells.Item(19, 2).Value2 = "4. Send for signing"
    SetHelp 20 "5. Part 1 signed" "Click Save as PDF on Print Part 2, combine it with the signed Part 1 and the Bankline sheet, and send for authorisation." "Once Part 2 is signed too, send the signed PDF with the Bankline sheet for authorisation."
    $h.Cells.Item(20, 2).Value2 = "5. Signed"
    $h.Rows(19).AutoFit() | Out-Null; $h.Rows(20).AutoFit() | Out-Null

    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Part 1", "", "", "", "", "", "One PDF: Save as PDF on Print Part 1 makes Part 1 (page 1) and Part 2 (page 2); Part 2's own Save as PDF removed; Part 2 has no bank details; Part 2 date prepared and total fixed.")
    if ((Chain $xl) -ne '') { throw "Audit Log not intact" }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
