$filePath = "c:\Users\DELLL\Downloads\PPC Tools\Rule Changer for SI\Negative Word Rule Changer\BulkNegativeWordRulesTemplate.xlsx"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
try {
    $workbook = $excel.Workbooks.Open($filePath)
    $sheet = $workbook.Sheets.Item(1)

    # Get the used range
    $usedRange = $sheet.UsedRange
    $rows = $usedRange.Rows.Count
    $cols = $usedRange.Columns.Count

    Write-Output "File: $filePath"
    Write-Output "Total Rows: $rows"
    Write-Output "Total Cols: $cols"

    # Print first 5 rows to identify headers
    for ($r = 1; $r -le 5; $r++) {
        $rowLine = "Row $r : "
        for ($c = 1; $c -le $cols; $c++) {
            $val = $sheet.Cells.Item($r, $c).Text
            if ($val -ne "") {
                $rowLine += "[$c]$val  "
            }
        }
        Write-Output $rowLine
    }
}
finally {
    if ($workbook) { $workbook.Close($false) }
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
}
