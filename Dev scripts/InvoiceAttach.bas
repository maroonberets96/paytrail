Option Explicit

' Attach the invoice: when a requisition is saved as PDF, the user can pick the invoice(s) and they are
' added after Part 1 and Part 2 in the same PDF (Part 1, Part 2, then the invoice pages).
' PDFs are joined with qpdf (free, open source), kept in a Tools\qpdf folder next to the register
' (live: Admin\Tools\qpdf). Photos (JPG / PNG) are turned into an A4 PDF page by Excel first.
' If anything goes wrong the requisition PDF is still saved on its own and the user is told.
' Once attached, it asks whether to remove the originals from "1. Invoices to be processed".

Private Const INVOICE_FOLDER As String = "1. Invoices to be processed"
Private Const QPDF_SUB As String = "Tools\qpdf\qpdf.exe"

' Asks for the invoice(s) to attach. Returns:
'   True with files filled (one path per item), or True with an empty collection = no invoice;
'   False = the user cancelled, so stop the save.
Public Function PickInvoices(ByVal reqNo As String, ByRef files As Collection) As Boolean
    Dim ans As VbMsgBoxResult, fd As FileDialog, i As Long, startAt As String

    Set files = New Collection
    ans = MsgBox("Combine the invoice with the " & reqNo & " req sheet?" & vbCrLf & vbCrLf & _
                 "Yes: select the files you want combined with the req sheet (PDF or photo). They go after Part 1 and Part 2 in the same PDF." & vbCrLf & _
                 "No: save the req sheet on its own.", vbYesNoCancel + vbQuestion, "Save as PDF")
    If ans = vbCancel Then Exit Function
    If ans = vbNo Then PickInvoices = True: Exit Function

    startAt = LocalFolder(ThisWorkbook.path)
    If startAt <> "" Then
        If FolderExists(startAt & "\" & INVOICE_FOLDER) Then startAt = startAt & "\" & INVOICE_FOLDER
        startAt = startAt & "\"
    End If

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select the files you want combined with the " & reqNo & " req sheet (hold Ctrl to select more than one)"
        .ButtonName = "Combine"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "Invoices (PDF or photo)", "*.pdf;*.jpg;*.jpeg;*.png"
        If startAt <> "" Then .InitialFileName = startAt
        If .Show <> -1 Then Exit Function          ' Cancel: nothing saved, nothing locked
        For i = 1 To .SelectedItems.Count
            files.Add CStr(.SelectedItems(i))
        Next i
    End With
    PickInvoices = True
End Function

' Adds the invoices after the pages already in reqPdf (which the register has just saved).
' Returns "" when done, otherwise what went wrong (reqPdf is then left as it was).
Public Function AttachInvoices(ByVal reqPdf As String, ByVal files As Collection) As String
    Dim qpdf As String, tmp As String, f As Variant, part As String, n As Long, cmd As String
    Dim rc As Long, outPdf As String, why As String

    qpdf = QpdfPath()
    If qpdf = "" Then AttachInvoices = "the PDF tool (qpdf) isn't in the register's Tools folder": Exit Function

    tmp = Environ$("TEMP") & "\PayTrail req " & Format$(Now, "yyyymmdd hhnnss")
    On Error GoTo Failed
    MkDir tmp
    FileCopy reqPdf, tmp & "\req.pdf"
    cmd = """" & qpdf & """ --empty --pages """ & tmp & "\req.pdf"""
    For Each f In files
        n = n + 1
        Select Case LCase$(Mid$(f, InStrRev(f, ".") + 1))
        Case "pdf"
            part = tmp & "\inv" & n & ".pdf"
            FileCopy CStr(f), part                  ' a local copy: OneDrive may only have the file online
        Case "jpg", "jpeg", "png"
            part = tmp & "\inv" & n & ".pdf"
            ImageToPdf CStr(f), part
        Case Else
            AttachInvoices = InvFileName(f) & " isn't a PDF or a photo": GoTo Tidy
        End Select
        cmd = cmd & " """ & part & """"
    Next f
    outPdf = tmp & "\out.pdf"
    cmd = cmd & " -- """ & outPdf & """"

    ' 0 = done, 3 = done with warnings (e.g. a slightly damaged invoice that qpdf repaired)
    rc = CreateObject("WScript.Shell").Run(cmd, 0, True)
    If (rc <> 0 And rc <> 3) Or Dir$(outPdf) = "" Then
        If rc = 2 Then
            why = "an invoice couldn't be read (it may be password-protected or damaged)"
        Else
            why = "the PDF tool stopped with error " & rc
        End If
        AttachInvoices = why: GoTo Tidy
    End If
    FileCopy outPdf, reqPdf

Tidy:
    On Error Resume Next
    Kill tmp & "\*.*"
    RmDir tmp
    Exit Function
Failed:
    AttachInvoices = Err.Description
    Resume Tidy
End Function

' After the invoices are in the requisition PDF: asks whether to remove the originals from
' "1. Invoices to be processed" (or its subfolders). Files picked from anywhere else are never removed.
Public Sub OfferRemoveOriginals(ByVal files As Collection, ByVal reqNo As String)
    Dim f As Variant, inFolder As New Collection, names As String
    For Each f In files
        If InFolder1(f) Then inFolder.Add f: names = names & vbCrLf & "- " & InvFileName(f)
    Next f
    If inFolder.Count = 0 Then Exit Sub
    If MsgBox("The invoice is now in the " & reqNo & " PDF." & vbCrLf & vbCrLf & _
              "Remove the original from " & INVOICE_FOLDER & "?" & names, _
              vbYesNo + vbQuestion, "Save as PDF") <> vbYes Then Exit Sub
    On Error Resume Next
    For Each f In inFolder
        Kill CStr(f)
        If Err.Number = 0 Then
            AuditLog.WriteLog "Invoice file removed", "Print Req", , reqNo, , , , CStr(f)
        Else
            MsgBox InvFileName(f) & " couldn't be removed: " & Err.Description, vbExclamation, "Save as PDF"
            Err.Clear
        End If
    Next f
End Sub

' For the Saved message: invoices picked from outside "1. Invoices to be processed" stay where they are.
Public Function OutsideNote(ByVal files As Collection) As String
    Dim f As Variant, names As String
    For Each f In files
        If Not InFolder1(f) Then names = names & IIf(names = "", "", "; ") & InvFileName(f)
    Next f
    If names <> "" Then OutsideNote = vbCrLf & "Not in " & INVOICE_FOLDER & ", so left where it is: " & names
End Function

Private Function InFolder1(ByVal path As String) As Boolean
    InFolder1 = InStr(1, path, "\" & INVOICE_FOLDER & "\", vbTextCompare) > 0
End Function

Public Function InvFileName(ByVal path As String) As String
    InvFileName = Mid$(path, InStrRev(path, "\") + 1)
End Function

Public Function InvFileNames(ByVal files As Collection) As String
    Dim f As Variant
    For Each f In files
        InvFileNames = InvFileNames & IIf(InvFileNames = "", "", "; ") & InvFileName(f)
    Next f
End Function

' A photo of an invoice as a one-page A4 PDF: portrait or landscape to suit, fitted inside 1 cm margins.
Private Sub ImageToPdf(ByVal img As String, ByVal outPdf As String)
    Dim wb As Workbook, ws As Worksheet, shp As Shape, landscape As Boolean, pw As Double, ph As Double
    Dim s As Double, m As Double, screenOn As Boolean

    screenOn = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set wb = Workbooks.Add(xlWBATWorksheet)
    On Error GoTo Failed
    Set ws = wb.Worksheets(1)
    Set shp = ws.Shapes.AddPicture(img, msoFalse, msoTrue, 0, 0, -1, -1)
    shp.LockAspectRatio = msoTrue
    landscape = shp.Width > shp.Height
    m = Application.CentimetersToPoints(1)
    pw = Application.CentimetersToPoints(IIf(landscape, 29.7, 21)) - 2 * m
    ph = Application.CentimetersToPoints(IIf(landscape, 21, 29.7)) - 2 * m
    s = pw / shp.Width
    If ph / shp.Height < s Then s = ph / shp.Height
    shp.Width = shp.Width * s * 0.95                    ' a little spare: printed size isn't exact
    With ws.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = IIf(landscape, xlLandscape, xlPortrait)
        .LeftMargin = m: .RightMargin = m: .TopMargin = m: .BottomMargin = m
        .HeaderMargin = 0: .FooterMargin = 0
        .CenterHorizontally = True: .CenterVertically = True
        .PrintArea = ws.Range(ws.Range("A1"), shp.BottomRightCell).Address
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
    End With
    ws.ExportAsFixedFormat Type:=xlTypePDF, FileName:=outPdf, Quality:=xlQualityStandard, _
        IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
    wb.Close False
    Application.ScreenUpdating = screenOn
    Exit Sub
Failed:
    Dim e As String
    e = Err.Description
    wb.Close False
    Application.ScreenUpdating = screenOn
    Err.Raise vbObjectError + 1, , InvFileName(img) & " couldn't be turned into a PDF page: " & e
End Sub

' qpdf.exe: Admin\Tools\qpdf beside the live register, or Tools\qpdf beside / one folder up from a copy.
Private Function QpdfPath() As String
    Dim base As String, c As Variant
    base = LocalFolder(ThisWorkbook.path)
    If base = "" Then Exit Function
    For Each c In Array(base & "\Admin\" & QPDF_SUB, base & "\" & QPDF_SUB, ParentFolder(base) & "\" & QPDF_SUB)
        If Dir$(CStr(c)) <> "" Then QpdfPath = CStr(c): Exit Function
    Next c
End Function

' The register's folder on this PC. When Excel gives a OneDrive web address (AutoSave on), it's
' matched against the folders OneDrive syncs (in the registry) to find the local copy. A shared folder
' added as a shortcut (like a shared Finance folder) is synced from part-way down someone else's OneDrive, so
' the start of the web path is dropped a folder at a time; the right folder is the one that holds the register.
Public Function LocalFolder(ByVal path As String) As String
    Dim reg As Object, keys As Variant, k As Variant, url As String, mount As String
    Dim rest As String, segs() As String, i As Long, j As Long, cand As String
    Const HKCU As Long = &H80000001
    Const ROOT As String = "Software\SyncEngines\Providers\OneDrive"

    If LCase$(Left$(path, 4)) <> "http" Then LocalFolder = path: Exit Function
    On Error GoTo Done
    Set reg = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
    reg.EnumKey HKCU, ROOT, keys
    If Not IsArray(keys) Then Exit Function
    For Each k In keys
        url = "": mount = ""
        reg.GetStringValue HKCU, ROOT & "\" & k, "UrlNamespace", url
        reg.GetStringValue HKCU, ROOT & "\" & k, "MountPoint", mount
        If url <> "" And mount <> "" Then
            If Right$(url, 1) <> "/" Then url = url & "/"
            If LCase$(Left$(path & "/", Len(url))) = LCase$(url) Then
                rest = Replace(Mid$(path & "/", Len(url) + 1), "%20", " ")
                If Right$(rest, 1) = "/" Then rest = Left$(rest, Len(rest) - 1)
                If rest = "" Then segs = Split("") Else segs = Split(rest, "/")
                For i = 0 To UBound(segs) + 1
                    cand = mount
                    For j = i To UBound(segs)
                        cand = cand & "\" & segs(j)
                    Next j
                    If Dir$(cand & "\" & ThisWorkbook.Name) <> "" Then LocalFolder = cand: Exit Function
                Next i
            End If
        End If
    Next k
Done:
End Function

Private Function ParentFolder(ByVal path As String) As String
    If InStrRev(path, "\") > 0 Then ParentFolder = Left$(path, InStrRev(path, "\") - 1)
End Function

Private Function FolderExists(ByVal path As String) As Boolean
    On Error Resume Next
    FolderExists = (GetAttr(path) And vbDirectory) = vbDirectory
End Function
