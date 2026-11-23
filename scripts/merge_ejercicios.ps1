param()

$dir = "C:\xampp\htdocs\Estadistica\Resultados"
$files = @("Ejercicio 38.xlsx","Ejercicio 53.xlsx","Ejercicio 67.xlsx","Ejercicio 83.xlsx","Ejercicio 84.xlsx")

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$wbNew = $excel.Workbooks.Add()

foreach ($f in $files) {
    $path = Join-Path $dir $f
    $wbSrc = $excel.Workbooks.Open($path, 0, $true)
    foreach ($ws in $wbSrc.Worksheets) {
        $ws.Copy($wbNew.Worksheets.Item($wbNew.Worksheets.Count))
    }
    $wbSrc.Close($false)
    Write-Output "Copiada hoja de: $f"
}

# borrar las hojas en blanco originales del libro nuevo (Hoja1, Hoja2, Hoja3 por defecto)
while ($wbNew.Worksheets.Count -gt $files.Count) {
    $wbNew.Worksheets.Item(1).Delete()
}

$outPath = Join-Path $dir "Taller IC - Ejercicios 38-53-67-83-84.xlsx"
$wbNew.SaveAs($outPath, 51)
$wbNew.Close($false)
$excel.Quit()

Write-Output "=== LISTO: $outPath ==="
