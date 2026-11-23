param()

$files = Get-ChildItem "C:\Users\angel\Downloads" | Where-Object { $_.Name -in @("PLANTILLA IC PARA LA VARIANZA Y COCIENTE DE VARIANZAS.xlsx") }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

foreach ($f in $files) {
    Write-Output "=========================================="
    Write-Output "ARCHIVO: $($f.Name)"
    $wb = $excel.Workbooks.Open($f.FullName, 0, $true)
    foreach ($ws in $wb.Worksheets) {
        Write-Output "  -- Hoja: $($ws.Name)  (Shapes: $($ws.Shapes.Count))"
        foreach ($shp in $ws.Shapes) {
            Write-Output ("     Shape: " + $shp.Name + " Type=" + $shp.Type + " W=" + [Math]::Round($shp.Width) + " H=" + [Math]::Round($shp.Height))
        }
        $used = $ws.UsedRange
        $rows = [Math]::Min($used.Rows.Count, 15)
        $cols = [Math]::Min($used.Columns.Count, 8)
        for ($r = 1; $r -le $rows; $r++) {
            $rowVals = @()
            for ($c = 1; $c -le $cols; $c++) {
                $cell = $ws.Cells.Item($r, $c)
                $val = $cell.Text
                if ($val -and $val.Trim().Length -gt 0) {
                    $rowVals += $val.Trim()
                }
            }
            if ($rowVals.Count -gt 0) {
                Write-Output ("    R" + $r + ": " + ($rowVals -join " | "))
            }
        }
    }
    $wb.Close($false)
}

$excel.Quit()
