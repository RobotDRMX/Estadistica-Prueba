param()
$path = "C:\xampp\htdocs\Estadistica\Resultados\Ejercicio 38.xlsx"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open($path)
$ws = $wb.Worksheets.Item("Ejercicio 38")

$ws.Range("C7").Value2 = 0.99
$ws.Cells.Item(1,1).Value2 = "Ejercicio 38 - Maquina produce varillas metalicas; n=10 diametros (cm), poblacion normal. IC 99% para el diametro medio."

$wb.Save()
$wb.Close($false)
$excel.Quit()
Write-Output "Actualizado a 99%."
