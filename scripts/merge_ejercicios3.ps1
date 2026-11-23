param()

$dir = "C:\xampp\htdocs\Estadistica\Resultados"
$files = @("Ejercicio 38.xlsx","Ejercicio 53.xlsx","Ejercicio 67.xlsx","Ejercicio 83.xlsx","Ejercicio 84.xlsx")

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $true
$excel.DisplayAlerts = $false

$wbNew = $excel.Workbooks.Add()
$wbNew.Activate()
Start-Sleep -Milliseconds 300

foreach ($f in $files) {
    $path = Join-Path $dir $f
    $wbSrc = $excel.Workbooks.Open($path, 0, $true)
    Start-Sleep -Milliseconds 300

    $wbNew.Activate()
    $target = $wbNew.Worksheets.Item($wbNew.Worksheets.Count)
    $target.Activate()
    Start-Sleep -Milliseconds 200

    $srcSheet = $wbSrc.Worksheets.Item(1)
    $srcSheet.Copy($target)
    Start-Sleep -Milliseconds 500

    $wbSrc.Close($false)
    Start-Sleep -Milliseconds 300

    Write-Output ("Tras " + $f + ": count=" + $wbNew.Worksheets.Count + " names=[" + (($wbNew.Worksheets | ForEach-Object {$_.Name}) -join ", ") + "]")
}

$namesWanted = @("Ejercicio 38","Ejercicio 53","Ejercicio 67","Ejercicio 83","Ejercicio 84")
$toDelete = @()
foreach ($ws in $wbNew.Worksheets) {
    if ($namesWanted -notcontains $ws.Name) { $toDelete += $ws.Name }
}
foreach ($n in $toDelete) { $wbNew.Worksheets.Item($n).Delete() }

Write-Output ("Final: count=" + $wbNew.Worksheets.Count + " names=[" + (($wbNew.Worksheets | ForEach-Object {$_.Name}) -join ", ") + "]")

$outPath = Join-Path $dir "Taller IC - Ejercicios 38-53-67-83-84.xlsx"
if (Test-Path $outPath) { Remove-Item $outPath -Force }
$wbNew.SaveAs($outPath, 51)
$wbNew.Close($false)
$excel.Quit()

Write-Output "=== LISTO: $outPath ==="
