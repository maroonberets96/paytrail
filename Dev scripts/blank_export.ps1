# Exports a blank Print Req (Part 1 page 1, Part 2 page 2) from a copy of the register.
# -mark: shades each field cell in its own colour (for finding field positions) and writes fields.json.
param([string]$pw, [string]$book, [string]$out, [switch]$mark)
$ErrorActionPreference = 'Stop'
# name, cell, type, options
$fields = @(
    @('ReqNo','A8','Tx'), @('DatePrepared','E8','Tx'), @('RequestType','G8','Ch'), @('FullPart','H8','Ch'),
    @('Payee','A12','Tx'), @('SupplierAccountNo','E12','Tx'), @('InvoiceDateNo','G12','Tx'),
    @('SortCode','A15','Tx'), @('BankAccountNo','B15','Tx'),
    @('Total','G25','Tx'),
    @('ReqNo','A55','Tx'), @('DatePrepared','E55','Tx'), @('RequestType','G55','Ch'), @('FullPart','H55','Ch'),
    @('Payee','A59','Tx'), @('Total','G59','Tx')
)
for ($i = 1; $i -le 5; $i++) {
    $r = 18 + $i
    $fields += ,@("PHC$i","A$r",'Ch'); $fields += ,@("Description$i","B$r",'Tx'); $fields += ,@("ServiceCharge$i","D$r",'Ch')
    $fields += ,@("Cyclical$i","E$r",'Ch'); $fields += ,@("Void$i","F$r",'Ch'); $fields += ,@("Address$i","G$r",'Tx'); $fields += ,@("Amount$i","H$r",'Tx')
}
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 3
try {
    $wb = $xl.Workbooks.Open($book)
    $wb.Unprotect($pw)
    $ws = $wb.Worksheets.Item("Print Req"); $ws.Visible = -1; $ws.Unprotect($pw)
    $xl.Calculation = -4135   # manual: nothing recalculates over the blanks
    # all four optional columns in place (what ArrangeRow does with nothing spare)
    for ($r = 18; $r -le 23; $r++) {
        $ws.Range("B$r").MergeArea.UnMerge()
        $ws.Range("D${r}:G$r").FormulaR1C1 = $ws.Range("AJ${r}:AM$r").Value2
        $ws.Range("B${r}:C$r").Merge()
    }
    # headings
    $ws.Range("A18").Value2 = "Per/Hos/Cen"; $ws.Range("B18").Value2 = "Description (Period)"
    $ws.Range("D18").Value2 = "Service Charge"; $ws.Range("E18").Value2 = "Cyclical"; $ws.Range("F18").Value2 = "Void"
    $ws.Range("G18").Value2 = "Address"; $ws.Range("H18").Value2 = "Amount"
    $ws.Range("E11").Value2 = "SUPPLIER ACCOUNT NO"; $ws.Range("G11").Value2 = "INVOICE DATE"; $ws.Range("H11").Value2 = "INV NO"
    $ws.Range("A17").Value2 = "PAYMENT BREAKDOWN"
    # blank values
    foreach ($a in 'A8','E8','G8','H8','A12','E12','G12','A15','B15','A25','G25','A55','E55','G55','H55','A59','G59') { $ws.Range($a).MergeArea.Value2 = "" }
    for ($r = 19; $r -le 23; $r++) {
        foreach ($c in 'A','B','D','E','F','G','H') { $ws.Range("$c$r").MergeArea.Value2 = "" }
        $ws.Rows.Item($r).Hidden = $false; $ws.Rows.Item($r).RowHeight = 26
        # same line under each row as the first line has
        foreach ($e in @(9)) {
            $src = $ws.Range("A19:H19").Borders.Item($e); $dst = $ws.Range("A${r}:H$r").Borders.Item($e)
            if ($src.LineStyle -ne -4142) { $dst.LineStyle = $src.LineStyle; $dst.Weight = $src.Weight; $dst.Color = $src.Color }
        }
    }
    $ps = $ws.PageSetup
    $ps.RightFooter = "&8&K8C8C8CBlank template - take the Req No from the Payments Register  |  Page &P of &N"
    $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = $false
    if ($mark) {
        $list = @(); $i = 0
        foreach ($f in $fields) {
            $i++
            $ws.Range($f[1]).MergeArea.Interior.Color = [double](255 + 256 * ($i * 4))
            $list += [pscustomobject]@{ name = $f[0]; cell = $f[1]; type = $f[2]; g = $i * 4 }
        }
        $list | ConvertTo-Json | Set-Content ($out + ".json") -Encoding UTF8
    }
    $ws.ExportAsFixedFormat(0, $out, 0, $false, $false)
    $wb.Close($false); $wb = $null
    "Exported $out"
}
catch { "FAILED at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit() }
