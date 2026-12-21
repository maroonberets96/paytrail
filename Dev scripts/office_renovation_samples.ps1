# Sample requisition PDFs showing Office Renovation. Opens the register read-only and never saves:
# the Y/N values and the 5-line example only exist for the PDFs.
param([Parameter(Mandatory)][string]$pw, [Parameter(Mandatory)][string]$book, [Parameter(Mandatory)][string]$outDir)
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($book, 0, $true); $xl.EnableEvents = $false; $wb.Unprotect($pw)
    foreach ($ws in $wb.Worksheets) { $ws.Unprotect($pw) }
    $lo = $wb.Worksheets.Item("Payments").ListObjects.Item("tblPay")
    function Col($n) { $lo.ListColumns.Item($n).Index }
    function LineRow($req, $line) { $k = $lo.ListColumns.Item("Key").DataBodyRange.Value2; for ($i = 1; $i -le $k.GetLength(0); $i++) { if ($k[$i, 1] -eq "$req|$line") { return $i } }; throw "$req line $line not found" }
    function Set1($req, $line, $field, $v) { $c = $lo.DataBodyRange.Cells((LineRow $req $line), (Col $field)); if ($v -is [string]) { $c.Value2 = [string]$v } else { $c.Value2 = [double]$v } }

    # Contractor, 2 lines: line 1 Y, line 2 N
    Set1 'REQ-2026-0015' 1 'Office Renovation' 'Y'; Set1 'REQ-2026-0015' 2 'Office Renovation' 'N'
    # Staff Expense and Utility: Y
    Set1 'REQ-2026-0009' 1 'Office Renovation' 'Y'
    Set1 'REQ-2026-0016' 1 'Office Renovation' 'Y'
    # Contractor, 5 lines: Y, N, Y, blank, Y with long text
    $req = 'REQ-2026-0002'; $first = LineRow $req 1
    while (@($lo.ListColumns.Item("Req No").DataBodyRange.Value2 | Where-Object { $_ -eq $req }).Count -lt 5) { $lo.ListRows.Add($first + 1) | Out-Null; $lo.DataBodyRange.Cells($first + 1, (Col "Req No")).Value2 = $req }
    $xl.Calculate()
    $desc = 'Strip out and refurbishment of ground floor office: new partitions and doors', 'Replacement of consumer unit, full EICR test and certificate', 'LED lighting, power and data to new workstations and meeting room', 'Repairs to communal entrance door closer', 'Decoration and new floor coverings throughout the office'
    $props = 'Head Office, Ground Floor', '12 High Street, Sampletown AB1 2CD', 'Head Office, Ground Floor', 'Flat 1, 4 Oak Avenue, Sampletown AB1 3EF', 'Head Office, 1st and Ground Floor'
    for ($k = 0; $k -lt 5; $k++) {
        $n = $k + 1
        Set1 $req $n 'Per/Hos/Cen' @('Cen', 'Per', 'Cen', 'Hos', 'Cen')[$k]; Set1 $req $n 'Description / Work Type' $desc[$k]; Set1 $req $n 'Address / Property' $props[$k]
        Set1 $req $n 'Amount' @(4850, 655, 2310.5, 145, 3275.25)[$k]; Set1 $req $n 'Office Renovation' @('Y', 'N', 'Y', '', 'Y')[$k]
        Set1 $req $n 'Service Charge' @('N', 'Y', 'N', 'Y', 'N')[$k]; Set1 $req $n 'Cyclical' 'N'; Set1 $req $n 'Void' 'N'
    }

    $p = $wb.Worksheets.Item("Print Req"); $p.Visible = -1
    $p.PageSetup.RightFooter = "&8&K8C8C8CSAMPLE - not for payment  |  Page &P of &N"
    foreach ($q in @(@('REQ-2026-0015', 'SAMPLE - Contractor 2 lines (Office Renovation Y and N) REQ-2026-0015 - Part 1 and 2.pdf', 1),
                     @('REQ-2026-0009', 'SAMPLE - Staff Expense (Office Renovation) REQ-2026-0009 - Part 1 and 2.pdf', 1),
                     @('REQ-2026-0016', 'SAMPLE - Utility (Office Renovation) REQ-2026-0016 - Part 1 and 2.pdf', 1),
                     @('REQ-2026-0002', 'SAMPLE - Contractor 5 lines (Office Renovation on 3) - Part 1 and 2.pdf', 3))) {
        $p.Range("A8").Value2 = $q[0]; $xl.Calculate(); [void]$xl.Run("Module1.FitLineRows"); $xl.Calculate()
        $path = Join-Path $outDir $q[1]
        $p.ExportAsFixedFormat(0, $path)
        "$($q[0]): pages=$($p.PageSetup.Pages.Count) expected labels=$($q[2]) -> $path"
    }
}
catch { "ERR at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)" }
finally { if ($wb) { $wb.Close($false) }; $xl.Quit() }
