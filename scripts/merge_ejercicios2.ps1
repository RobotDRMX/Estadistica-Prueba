param()

$dir = "C:\xampp\htdocs\Estadistica\Resultados"
$files = @("Ejercicio 38.xlsx","Ejercicio 53.xlsx","Ejercicio 67.xlsx","Ejercicio 83.xlsx","Ejercicio 84.xlsx")

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$wbNew = $excel.Workbooks.Add()
Write-Output ("Inicial: count=" + $wbNew.Worksheets.Count + " names=" + (($wbNew.Worksheets | ForEach-Object {$_.Name}) -join ","))

foreach ($f in $files) {
    $path = Join-Path $dir $f
    $wbSrc = $excel.Workbooks.Open($path, 0, $true)
    $lastSheet = $wbNew.Worksheets.Item($wbNew.Worksheets.Count)
    foreach ($ws in $wbSrc.Worksheets) {
        $ws.Copy($null, $lastSheet)
    }
    $wbSrc.Close($false)
    Write-Output ("Tras copiar " + $f + ": count=" + $wbNew.Worksheets.Count + " names=" + (($wbNew.Worksheets | ForEach-Object {$_.Name}) -join ","))
}

$outPath = Join-Path $dir "Taller IC - Ejercicios 38-53-67-83-84.xlsx"
if (Test-Path $outPath) { Remove-Item $outPath -Force }

# borrar hojas en blanco originales (todo lo que no vino de los archivos fuente)
$namesWanted = @("Ejercicio 38","Ejercicio 53","Ejercicio 67","Ejercicio 83","Ejercicio 84")
$toDelete = @()
foreach ($ws in $wbNew.Worksheets) {
    if ($namesWanted -notcontains $ws.Name) { $toDelete += $ws.Name }
}
foreach ($n in $toDelete) { $wbNew.Worksheets.Item($n).Delete() }

Write-Output ("Final: count=" + $wbNew.Worksheets.Count + " names=" + (($wbNew.Worksheets | ForEach-Object {$_.Name}) -join ","))

$wbNew.SaveAs($outPath, 51)
$wbNew.Close($false)
$excel.Quit()

Write-Output "=== LISTO: $outPath ==="
