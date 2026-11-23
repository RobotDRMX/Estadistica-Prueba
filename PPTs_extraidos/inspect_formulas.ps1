param(
    [string]$File,
    [string]$SheetName
)

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open($File, 0, $true)
$ws = $wb.Worksheets.Item($SheetName)
$used = $ws.UsedRange
$rows = $used.Rows.Count
$cols = $used.Columns.Count + 6
Write-Output "Rows: $rows Cols: $cols"
for ($r = 1; $r -le $rows; $r++) {
    for ($c = 1; $c -le $cols; $c++) {
        $cell = $ws.Cells.Item($r, $c)
        $f = $cell.Formula
        $t = $cell.Text
        if (($f -and $f.ToString().Trim().Length -gt 0)) {
            Write-Output ("R" + $r + "C" + $c + " [" + $cell.Address($false,$false) + "]  Text=" + $t + "  Formula=" + $f)
        }
    }
}
$wb.Close($false)
$excel.Quit()
