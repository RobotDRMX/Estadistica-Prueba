param()
$outDir = "C:\xampp\htdocs\Estadistica\Parcial II"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$wb = $excel.Workbooks.Add()
$ws = $wb.Worksheets.Item(1)
$ws.Name = "Ejercicio 1"
$ws.Columns.Item("A").ColumnWidth = 42
$ws.Columns.Item("B").ColumnWidth = 12

$ws.Range("A1:N1").Merge() | Out-Null
$ws.Range("A1").Value2 = "Ejercicio 1 (Parcial II) - Sustancia quimica en 2 estaciones de un rio, poblaciones normales con varianzas DIFERENTES. IC 90% para la diferencia de medias."
$ws.Range("A1").WrapText = $true
$ws.Rows.Item(1).RowHeight = 30

$ws.Cells.Item(2,1).Value2 = "1. DATOS"
$ws.Cells.Item(2,2).Value2 = "POB NORMALES"
$ws.Cells.Item(2,3).Value2 = "sigma1^2 <> sigma2^2"
$ws.Cells.Item(2,5).Value2 = "2. INTERVALO PEDIDO"
$ws.Cells.Item(2,7).Value2 = "TABLA C7"
$ws.Range("A2,B2,C2,E2,G2").Font.Bold = $true

$ws.Cells.Item(3,1).Value2 = "n1 (estacion 1)"
$ws.Cells.Item(3,2).Value2 = 15
$ws.Cells.Item(4,1).Value2 = "n2 (estacion 2)"
$ws.Cells.Item(4,2).Value2 = 12
$ws.Cells.Item(5,1).Value2 = "x1-bar (mg/L)"
$ws.Cells.Item(5,2).Value2 = 3.84
$ws.Cells.Item(6,1).Value2 = "x2-bar (mg/L)"
$ws.Cells.Item(6,2).Value2 = 1.49
$ws.Cells.Item(7,1).Value2 = "s1"
$ws.Cells.Item(7,2).Value2 = 3.07
$ws.Cells.Item(8,1).Value2 = "s2"
$ws.Cells.Item(8,2).Value2 = 0.80
$ws.Cells.Item(8,5).Value2 = "3. CALCULO DE t(alpha/2,v)"
$ws.Cells.Item(8,5).Font.Bold = $true

$ws.Cells.Item(9,1).Value2 = "G.C."
$ws.Cells.Item(9,2).Value2 = 0.90
$ws.Cells.Item(9,3).Value2 = "x1-x2"
$ws.Cells.Item(9,4).Formula = "=B5-B6"

$ws.Cells.Item(10,1).Value2 = "alpha"
$ws.Cells.Item(10,2).Formula = "=1-B9"
$ws.Cells.Item(10,5).Formula = "=TINV(B10,B13)"
$ws.Cells.Item(10,9).Value2 = "5. CONCLUSION"
$ws.Cells.Item(10,9).Font.Bold = $true

$ws.Cells.Item(11,1).Value2 = "alpha/2"
$ws.Cells.Item(11,2).Formula = "=B10/2"

$ws.Cells.Item(12,1).Value2 = "Error estandar = raiz(s1^2/n1 + s2^2/n2)"
$ws.Cells.Item(12,2).Formula = "=SQRT((B7^2/B3)+(B8^2/B4))"

$ws.Cells.Item(13,1).Value2 = "v (grados de libertad, Welch-Satterthwaite, redondeado)"
$ws.Cells.Item(13,2).Formula = "=ROUND(((B7^2/B3+B8^2/B4)^2)/(((B7^2/B3)^2/(B3-1))+((B8^2/B4)^2/(B4-1))),0)"

$ws.Cells.Item(14,1).Value2 = "4. CALCULO DEL INTERVALO"
$ws.Cells.Item(14,1).Font.Bold = $true

$ws.Cells.Item(16,1).Formula = "=D9-(E10*B12)"
$ws.Cells.Item(16,2).Value2 = "<"
$ws.Cells.Item(16,3).Value2 = "µ1-µ2"
$ws.Cells.Item(16,5).Value2 = "<"
$ws.Cells.Item(16,6).Formula = "=D9+(E10*B12)"

$ws.Range("I12:N13").Merge() | Out-Null
$ws.Range("I12").Formula = '="Con un "&TEXT(B9,"0%")&" de confianza, la diferencia en el contenido promedio de sustancia entre las dos estaciones esta entre "&TEXT(A16,"0.00")&" y "&TEXT(F16,"0.00")&" mg/L. "&IF(AND(A16<0,F16>0),"No hay diferencia significativa.","Si hay diferencia significativa.")'
$ws.Range("I12").WrapText = $true

$ws.Cells.Item(19,1).Value2 = "5 | EVIDENCIAS (pega aqui los pantallazos)"
$ws.Cells.Item(19,1).Font.Bold = $true
$ws.Range("A19:H19").Interior.Color = 0xD9D9D9
$ws.Cells.Item(20,1).Value2 = "StatGraphics / Calculadora R:"
$ws.Cells.Item(20,1).Font.Bold = $true
$ws.Cells.Item(33,1).Value2 = "Python:"
$ws.Cells.Item(33,1).Font.Bold = $true
$ws.Cells.Item(46,1).Value2 = "R:"
$ws.Cells.Item(46,1).Font.Bold = $true

$wb.SaveAs((Join-Path $outDir "Ejercicio 1.xlsx"), 51)
$wb.Close($false)
$excel.Quit()
Write-Output "Creado: Ejercicio 1.xlsx"
