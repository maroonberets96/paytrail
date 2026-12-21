# Attach the invoice (11/12/2026): Save as PDF on Print Req asks for the invoice(s) and adds them after Part 1 and
#  Part 2 in the same PDF. New module InvoiceAttach; SavePart1AsPDF in Module1 calls it. PDFs are joined with qpdf
#  (Tools\qpdf\qpdf.exe beside the register, or Admin\Tools\qpdf for live); photos (JPG/PNG) become an A4 page via Excel.
#  If attaching fails the requisition PDF is still saved on its own and the user is told. Run after update_pdf_name.ps1.
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book, [Parameter(Mandatory)][string]$module, [switch]$noSave)
$ErrorActionPreference = 'Stop'
$backupDir = Join-Path $env:TEMP "PayTrail register backups"
New-Item -ItemType Directory -Force $backupDir | Out-Null
Copy-Item -LiteralPath $book -Destination (Join-Path $backupDir ("register_backup_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsm"))
function Chain($x) { try { [string]$x.Run("AuditLog.CheckLogChain") } catch { "" } }
function Find-Line($cm, [string]$text, [int]$from = 1) {
    $hits = @($from..$cm.CountOfLines | Where-Object { $cm.Lines($_, 1).Trim() -eq $text })
    if ($hits.Count -ne 1) { throw "Expected 1 line '$text', found $($hits.Count)" }
    $hits[0]
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book)
    $xl.EnableEvents = $false
    $wb.Unprotect($pw)
    foreach ($n in 'Audit Log', 'Print Req') { $wb.Worksheets.Item($n).Unprotect($pw) }
    $chainBefore = Chain $xl                             # a known, earlier entry is allowed if unchanged
    if ($chainBefore -ne '') { "Audit Log already reports: $chainBefore (allowed if the update doesn't change it)" }

    $comps = $wb.VBProject.VBComponents
    if (@($comps | Where-Object { $_.Name -eq 'InvoiceAttach' }).Count) { throw "InvoiceAttach is already in this register" }
    $c = $comps.Add(1); $c.Name = 'InvoiceAttach'
    if ($c.CodeModule.CountOfLines -gt 0) { $c.CodeModule.DeleteLines(1, $c.CodeModule.CountOfLines) }
    $c.CodeModule.AddFromString((Get-Content -LiteralPath $module -Raw))

    $cm = $comps.Item("Module1").CodeModule
    # 1. variables
    $i = Find-Line $cm 'Dim target As String, status As String, payee As String, msg As String, newStatus As String'
    $cm.InsertLines($i + 1, '    Dim invoices As Collection, attachErr As String, attachNote As String')
    # 2. ask for the invoice once the save location is chosen (before anything is locked)
    $i = Find-Line $cm 'target = AskTarget(fileName & ".pdf")'
    if ($cm.Lines($i + 1, 1).Trim() -ne 'If target = "" Then Exit Sub') { throw "Line after AskTarget not as expected" }
    $cm.InsertLines($i + 2, '    If Not InvoiceAttach.PickInvoices(reqNo, invoices) Then Exit Sub')
    # 3. attach after the requisition PDF is saved
    $i = Find-Line $cm 'AuditLog.WriteLog IIf(reprint, "Part 1 and 2 PDF saved again", "Part 1 and 2 PDF saved"), "Print Req", , reqNo, , , "Rev " & rev, target'
    $cm.InsertLines($i + 1, (@(
        '    If invoices.Count > 0 Then',
        '        attachErr = InvoiceAttach.AttachInvoices(target, invoices)',
        '        If attachErr = "" Then',
        '            AuditLog.WriteLog "Invoice attached", "Print Req", , reqNo, , , "Rev " & rev, InvoiceAttach.InvFileNames(invoices)',
        '            attachNote = vbCrLf & vbCrLf & "Invoice attached: " & InvoiceAttach.InvFileNames(invoices) & InvoiceAttach.OutsideNote(invoices)',
        '        Else',
        '            AuditLog.WriteLog "Invoice not attached", "Print Req", , reqNo, , , "Rev " & rev, attachErr',
        '            attachNote = vbCrLf & vbCrLf & "The invoice could NOT be attached: " & attachErr & ". The requisition is saved on its own; add the invoice by hand."',
        '        End If',
        '    End If') -join "`r`n"))
    # 4. say so in the Saved message, then ask whether to remove the originals from 1. Invoices to be processed
    $i = Find-Line $cm 'IIf(newStatus = "", "", vbCrLf & "Status: " & newStatus & "."), vbInformation, "Save as PDF"'
    $cm.ReplaceLine($i, '           IIf(newStatus = "", "", vbCrLf & "Status: " & newStatus & ".") & attachNote, IIf(attachErr = "", vbInformation, vbExclamation), "Save as PDF"')
    $cm.InsertLines($i + 1, '    If invoices.Count > 0 And attachErr = "" Then InvoiceAttach.OfferRemoveOriginals invoices, reqNo')
    # 5. header comment
    $i = Find-Line $cm "' from the ""Suggested file name"" cell, e.g. REQ-2026-0001 - ABC Plumbing.pdf"
    $cm.InsertLines($i + 1, "' The invoice can be attached too: it goes after Part 2 in the same PDF (see InvoiceAttach).")

    $xl.Run("Module1.FitLineRows")                       # compiles Module1; fails here if there's an error
    $xl.Run("InvoiceAttach.InvFileName", "C:\a\b.pdf") | Out-Null

    $xl.Run("AuditLog.WriteLog", "Register updated", "Print Req", "", "", "", "", "", "Save as PDF can attach the invoice (PDF or photo) after Part 1 and Part 2 in the same PDF.")
    if ((Chain $xl) -ne $chainBefore) { throw "Audit Log check changed: $(Chain $xl)" }
    if ($noSave) { "Checks passed (not saved)."; $wb.Close($false); $wb = $null; return }
    if (-not $xl.Run("AutoSave.SaveNow")) { throw "SaveNow returned False" }
    $wb.Saved = $true; $wb.Close($false); $wb = $null
    "Done."
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
