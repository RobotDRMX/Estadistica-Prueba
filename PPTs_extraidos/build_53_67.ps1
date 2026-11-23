param()

$outDir = "C:\xampp\htdocs\Estadistica\Resultados"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

# ================= Ejercicio 53 (IC para una proporcion) =================
$wb = $excel.Workbooks.Add()
$ws = $wb.Worksheets.Item(1)
$ws.Name = "Ejercicio 53"
$ws.Cells.Item(1,1).Value2 = "Ejercicio 53 - Muestra de 140 estudiantes, 74 de estratos altos. IC 90% para la proporcion poblacional."
$ws.Columns.Item("A").ColumnWidth = 8
$ws.Columns.Item("B").ColumnWidth = 32

$ws.Cells.Item(2,2).Value2 = "1. DATOS"
$ws.Cells.Item(2,5).Value2 = "2. INTERVALO PEDIDO"
$ws.Cells.Item(2,7).Value2 = "TABLA C6"
$ws.Range("B2,E2,G2").Font.Bold = $true

$ws.Cells.Item(3,2).Value2 = "Pob n>=30 (aprox. normal)"
$ws.Cells.Item(4,2).Value2 = "x (con la caracteristica)"
$ws.Cells.Item(4,3).Value2 = 74
$ws.Cells.Item(5,2).Value2 = "n"
$ws.Cells.Item(5,3).Value2 = 140
$ws.Cells.Item(6,2).Value2 = "p-hat"
$ws.Cells.Item(6,3).Formula = "=C4/C5"
$ws.Cells.Item(7,2).Value2 = "G.C."
$ws.Cells.Item(7,3).Value2 = 0.90
$ws.Cells.Item(8,2).Value2 = "alpha"
$ws.Cells.Item(8,3).Formula = "=1-C7"
$ws.Cells.Item(8,5).Value2 = "3. CALCULO DE Z(alpha/2)"
$ws.Cells.Item(8,5).Font.Bold = $true
$ws.Cells.Item(9,2).Value2 = "alpha/2"
$ws.Cells.Item(9,3).Formula = "=C8/2"
$ws.Cells.Item(10,5).Formula = "=NORMSINV(C7+C9)"
$ws.Cells.Item(10,9).Value2 = "5. CONCLUSION"
$ws.Cells.Item(10,9).Font.Bold = $true

$ws.Cells.Item(12,2).Value2 = "4. CALCULO DEL INTERVALO"
$ws.Cells.Item(12,2).Font.Bold = $true
$ws.Cells.Item(14,2).Formula = "=C6-(E10*SQRT(C6*(1-C6)/C5))"
$ws.Cells.Item(14,3).Value2 = "<"
$ws.Cells.Item(14,4).Value2 = "p"
$ws.Cells.Item(14,5).Value2 = "<"
$ws.Cells.Item(14,6).Formula = "=C6+(E10*SQRT(C6*(1-C6)/C5))"

$ws.Range("I12:N13").Merge() | Out-Null
$ws.Range("I12").Formula = '="Con un "&TEXT(C7,"0%")&" de confianza, la proporcion poblacional de estudiantes de estratos altos esta entre "&TEXT(B14,"0.0%")&" y "&TEXT(F14,"0.0%")&"."'
$ws.Range("I12").WrapText = $true

# evidencias
$ws.Cells.Item(17,1).Value2 = "5 | EVIDENCIAS (pega aqui los pantallazos)"
$ws.Cells.Item(17,1).Font.Bold = $true
$ws.Range("A17:H17").Interior.Color = 0xD9D9D9
$ws.Cells.Item(18,1).Value2 = "StatGraphics / Calculadora R:"
$ws.Cells.Item(18,1).Font.Bold = $true
$ws.Cells.Item(31,1).Value2 = "Python:"
$ws.Cells.Item(31,1).Font.Bold = $true
$ws.Cells.Item(44,1).Value2 = "R:"
$ws.Cells.Item(44,1).Font.Bold = $true

$wb.SaveAs((Join-Path $outDir "Ejercicio 53.xlsx"), 51)
$wb.Close($false)
Write-Output "Creado: Ejercicio 53.xlsx"

# ================= Ejercicio 67 (IC diferencia de dos proporciones) =================
$wb = $excel.Workbooks.Add()
$ws = $wb.Worksheets.Item(1)
$ws.Name = "Ejercicio 67"
$ws.Cells.Item(1,1).Value2 = "Ejercicio 67 - Colegio A: n=1000, 726 sin habito de lectura. Colegio B: n=760, 240 con habito. IC 95% para la diferencia de proporciones."
$ws.Columns.Item("A").ColumnWidth = 34
$ws.Columns.Item("B").ColumnWidth = 12

$ws.Cells.Item(2,1).Value2 = "1. DATOS"
$ws.Cells.Item(2,5).Value2 = "2. INTERVALO PEDIDO"
$ws.Cells.Item(2,7).Value2 = "TABLA C6"
$ws.Range("A2,E2,G2").Font.Bold = $true

$ws.Cells.Item(3,1).Value2 = "n1 (colegio A)"
$ws.Cells.Item(3,2).Value2 = 1000
$ws.Cells.Item(4,1).Value2 = "n2 (colegio B)"
$ws.Cells.Item(4,2).Value2 = 760
$ws.Cells.Item(5,1).Value2 = "Sin habito de lectura (colegio A)"
$ws.Cells.Item(5,2).Value2 = 726
$ws.Cells.Item(6,1).Value2 = "x1 = con habito, colegio A (B3-B5)"
$ws.Cells.Item(6,2).Formula = "=B3-B5"
$ws.Cells.Item(7,1).Value2 = "x2 = con habito, colegio B"
$ws.Cells.Item(7,2).Value2 = 240
$ws.Cells.Item(8,1).Value2 = "p1-hat"
$ws.Cells.Item(8,2).Formula = "=B6/B3"
$ws.Cells.Item(8,5).Value2 = "3. CALCULO DE Z(alpha/2)"
$ws.Cells.Item(8,5).Font.Bold = $true
$ws.Cells.Item(9,1).Value2 = "p2-hat"
$ws.Cells.Item(9,2).Formula = "=B7/B4"
$ws.Cells.Item(9,3).Value2 = "p1-p2"
$ws.Cells.Item(9,4).Formula = "=B8-B9"
$ws.Cells.Item(10,1).Value2 = "G.C."
$ws.Cells.Item(10,2).Value2 = 0.95
$ws.Cells.Item(10,5).Formula = "=NORMSINV(1-B12)"
$ws.Cells.Item(10,9).Value2 = "5. CONCLUSION"
$ws.Cells.Item(10,9).Font.Bold = $true
$ws.Cells.Item(11,1).Value2 = "alpha"
$ws.Cells.Item(11,2).Formula = "=1-B10"
$ws.Cells.Item(12,1).Value2 = "alpha/2"
$ws.Cells.Item(12,2).Formula = "=B11/2"

$ws.Cells.Item(13,1).Value2 = "4. CALCULO DEL INTERVALO"
$ws.Cells.Item(13,1).Font.Bold = $true
$ws.Cells.Item(15,1).Formula = "=D9-(E10*SQRT((B8*(1-B8)/B3)+(B9*(1-B9)/B4)))"
$ws.Cells.Item(15,2).Value2 = "<"
$ws.Cells.Item(15,3).Value2 = "p1-p2"
$ws.Cells.Item(15,5).Value2 = "<"
$ws.Cells.Item(15,6).Formula = "=D9+(E10*SQRT((B8*(1-B8)/B3)+(B9*(1-B9)/B4)))"

$ws.Range("I12:N13").Merge() | Out-Null
$ws.Range("I12").Formula = '="Con un "&TEXT(B10,"0%")&" de confianza, la diferencia entre las proporciones (colegio A - colegio B) esta entre "&TEXT(A15,"0.0%")&" y "&TEXT(F15,"0.0%")&". Si el intervalo incluye el cero, no hay diferencia significativa."'
$ws.Range("I12").WrapText = $true

# evidencias
$ws.Cells.Item(18,1).Value2 = "5 | EVIDENCIAS (pega aqui los pantallazos)"
$ws.Cells.Item(18,1).Font.Bold = $true
$ws.Range("A18:H18").Interior.Color = 0xD9D9D9
$ws.Cells.Item(19,1).Value2 = "StatGraphics / Calculadora R:"
$ws.Cells.Item(19,1).Font.Bold = $true
$ws.Cells.Item(32,1).Value2 = "Python:"
$ws.Cells.Item(32,1).Font.Bold = $true
$ws.Cells.Item(45,1).Value2 = "R:"
$ws.Cells.Item(45,1).Font.Bold = $true

$wb.SaveAs((Join-Path $outDir "Ejercicio 67.xlsx"), 51)
$wb.Close($false)
Write-Output "Creado: Ejercicio 67.xlsx"

$excel.Quit()
Write-Output "=== LISTO 53 y 67 ==="
