param()
$outDir = "C:\xampp\htdocs\Estadistica\Resultados"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$targets = @(
    @{ File="Ejercicio 38.xlsx"; Sheet="Ejercicio 38"; StartRow=17 },
    @{ File="Ejercicio 83.xlsx"; Sheet="Ejercicio 83"; StartRow=17 },
    @{ File="Ejercicio 84.xlsx"; Sheet="Ejercicio 84"; StartRow=17 }
)

foreach ($t in $targets) {
    $path = Join-Path $outDir $t.File
    $wb = $excel.Workbooks.Open($path)
    $ws = $wb.Worksheets.Item($t.Sheet)
    $r = $t.StartRow
    $ws.Cells.Item($r,1).Value2 = "5 | EVIDENCIAS (pega aqui los pantallazos)"
    $ws.Cells.Item($r,1).Font.Bold = $true
    $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,8)).Interior.Color = 0xD9D9D9
    $ws.Cells.Item($r+1,1).Value2 = "StatGraphics / Calculadora R:"
    $ws.Cells.Item($r+1,1).Font.Bold = $true
    $ws.Cells.Item($r+14,1).Value2 = "Python:"
    $ws.Cells.Item($r+14,1).Font.Bold = $true
    $ws.Cells.Item($r+27,1).Value2 = "R:"
    $ws.Cells.Item($r+27,1).Font.Bold = $true
    $wb.Save()
    $wb.Close($false)
    Write-Output ("Actualizado: " + $t.File)
}

$excel.Quit()
