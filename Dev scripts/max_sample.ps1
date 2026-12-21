param([Parameter(Mandatory)][string]$pw, [string]$book, [string]$outDir)
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 1
try {
    # Opened read-only and never saved: the sample data only exists for the PDFs
    $wb = $xl.Workbooks.Open($book, 0, $true); $wb.Unprotect($pw)
    foreach ($n in 'Payments', 'Payees', 'Print Part 1') { $wb.Worksheets.Item($n).Unprotect($pw) }
    $lo = $wb.Worksheets.Item("Payments").ListObjects.Item("tblPay")
    $pe = $wb.Worksheets.Item("Payees").ListObjects.Item("tblPayees")
    function Col($name) { $lo.ListColumns.Item($name).Index }
    function RowOf($req) { $ids = $lo.ListColumns.Item("Req No").DataBodyRange.Value2; for ($i = 1; $i -le $ids.GetLength(0); $i++) { if ($ids[$i, 1] -eq $req) { return $i } } }
    function LongPayee($old, $new) {
        $names = $pe.ListColumns.Item("Payee Name").DataBodyRange.Value2
        for ($i = 1; $i -le $names.GetLength(0); $i++) { if ($names[$i, 1] -eq $old) { $pe.ListColumns.Item("Payee Name").DataBodyRange.Cells($i, 1).Value2 = $new } }
    }
    function Fill($req, $lines) {
        $first = RowOf $req
        while ((@($lo.ListColumns.Item("Req No").DataBodyRange.Value2 | Where-Object { $_ -eq $req })).Count -lt $lines.Count) { $lo.ListRows.Add($first + 1) | Out-Null; $lo.DataBodyRange.Cells($first + 1, (Col "Req No")).Value2 = $req }
        for ($k = 0; $k -lt $lines.Count; $k++) {
            foreach ($f in $lines[$k].Keys) { $cell = $lo.DataBodyRange.Cells($first + $k, (Col $f)); $v = $lines[$k][$f]; if ($v -is [string]) { $cell.Value2 = [string]$v } else { $cell.Value2 = [double]$v } }
        }
    }

    # Utility, 5 lines, everything filled, long text
    LongPayee 'Northgate Energy' 'Northgate Energy Commercial Services Limited'
    $lo.DataBodyRange.Cells((RowOf 'REQ-2026-0006'), (Col 'Payee')).Value2 = 'Northgate Energy Commercial Services Limited'
    $props = '12 High Street, Sampletown AB1 2CD', 'Flat 1, 4 Oak Avenue, Sampletown AB1 3EF', '28 Maple Road, Sampletown AB1 4GH', '14 Cedar Close, Sampletown AB1 5JK', 'Birch Court Communal Areas, 1-40 Birch Court, Sampletown AB1 6LM'
    $lines = @()
    for ($k = 0; $k -lt 5; $k++) {
        $lines += @{ 'Per/Hos/Cen' = @('Per', 'Hos', 'Cen', 'Per', 'Hos')[$k]; 'Inv / Ref No' = 'INV-2026-000101'; 'Account No' = '00000000';
            'Inv / Meeting Date' = (Get-Date '2026-10-09').ToOADate(); 'Description / Work Type' = 'Gas and electricity charges for communal areas including standing charges, climate change levy and VAT adjustment';
            'Period' = '01/09/2026 - 30/09/2026'; 'Address / Property' = $props[$k]; 'Amount' = @(12345.67, 9876.54, 4321.09, 15000.00, 7777.77)[$k];
            'Service Charge' = @('Y', 'N', 'Y', 'Y', 'N')[$k]; 'Cyclical' = @('N', 'Y', 'Y', 'N', 'N')[$k]; 'Void' = @('Y', 'N', 'N', 'Y', 'Y')[$k] }
    }
    Fill 'REQ-2026-0006' $lines

    # Contractor, 5 lines
    $lines = @()
    for ($k = 0; $k -lt 5; $k++) {
        $lines += @{ 'Per/Hos/Cen' = @('Per', 'Hos', 'Cen', 'Per', 'Hos')[$k]; 'Inv / Ref No' = 'CON-2026-0102'; 'Inv / Meeting Date' = (Get-Date '2026-09-24').ToOADate();
            'Description / Work Type' = 'Replacement of consumer unit, full EICR test and certificate, remedial works to two circuits and making good'; 'Address / Property' = $props[$k];
            'Amount' = @(950, 655, 1250.5, 3400, 875.25)[$k]; 'Service Charge' = @('Y', 'N', 'Y', 'N', 'Y')[$k]; 'Cyclical' = @('Y', 'N', 'N', 'Y', 'N')[$k]; 'Void' = @('N', 'Y', 'N', 'N', 'Y')[$k] }
    }
    Fill 'REQ-2026-0002' $lines

    # Staff Expense, 5 receipts
    $lines = @()
    for ($k = 0; $k -lt 5; $k++) {
        $lines += @{ 'Per/Hos/Cen' = 'Cen'; 'Inv / Ref No' = "RCPT-2026-10-0$k"; 'Inv / Meeting Date' = (Get-Date "2026-10-0$($k+1)").ToOADate();
            'Description / Work Type' = 'Travel to and from tenant visits and property inspections including train fares and parking'; 'Address / Property' = 'Head office to regional site and back, two days of property inspections';
            'Amount' = @(123.45, 67.8, 210, 45.5, 99.99)[$k]; 'Service Charge' = @('Y', 'N', '', '', 'Y')[$k] }
    }
    Fill 'REQ-2026-0001' $lines

    $xl.Calculate()
    $p1 = $wb.Worksheets.Item("Print Part 1"); $p1.Visible = -1
    $p1.PageSetup.RightFooter = "&8&K8C8C8CSAMPLE - maximum text, not for payment  |  Page &P of &N"
    foreach ($q in @(@('REQ-2026-0006', 'SAMPLE max text - Utility - Part 1.pdf'), @('REQ-2026-0002', 'SAMPLE max text - Contractor - Part 1.pdf'), @('REQ-2026-0001', 'SAMPLE max text - Staff Expense - Part 1.pdf'))) {
        $p1.Range("A8").Value2 = $q[0]; $xl.Calculate(); $xl.Run("Module1.FitLineRows")
        $p1.ExportAsFixedFormat(0, (Join-Path $outDir $q[1]))
        "$($q[0]): pages=" + $p1.PageSetup.Pages.Count
    }
}
catch { "ERR at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)" }
finally { if ($wb) { $wb.Close($false) }; $xl.Quit() }
